# technical-proposal-writer

> 一个 Claude Code Skill：把一句话需求变成结构正确、行文专业、排版规范、可直接交付客户的
> **B 端技术建议书 / 解决方案 / 投标技术文件**，一键产出 Word（.docx）。

A Claude Code skill that turns a one-line request into a structurally-correct, professionally-written,
properly-typeset **enterprise (B2B) technical proposal / solution document / bid document**, delivered
directly as a formatted Word `.docx`.

## 它解决什么

写 B 端售前方案（智慧园区、智慧消防、智慧水务、智慧城市、安防、物联网、平台类……）耗时，且容易在
**章节结构、行文笔法、中文公文排版**上翻车。本 skill 把"**结构骨架 + 行文范式 + 中文公文排版**"沉淀为
可复用范式：模型用 Markdown 写内容，确定性脚本负责排版，产出可直接交付的 `.docx`——内容交给最擅长的
LLM，格式交给脚本统一保证。

## 特性

- **结构骨架与变体**：标准骨架（项目概述 → 需求分析 → 整体方案设计 → 各子系统方案 → 产品介绍）+
  重平台型 / 重场景型 / 轻量版三种变体；场景很多时支持"两级收敛"（需求侧按场景叙事、方案侧收敛为可交付单元）。
- **行文范式**：背景演进式、目标短语式、加粗引导式原则、场景三段式（业务特性 / 组网方案 / 选型）、
  点位清单式、平台组件式、选型判据句式、产品介绍式……每类都配"去具体化"的风格范例。
- **中文公文排版（脚本强制实现，单一事实源 `SPEC`）**：
  - 仿宋正文 12pt / 1.5 倍行距 / 两端对齐 / 首行缩进 2 字符；六级标题分级**自动编号**。
  - 功能特性表 / 技术参数表按内容**自动分配列宽**：序号、单位、是否、备注等**短文本列收窄不换行**，
    详细描述 / 规格等长列分到更多宽度。
  - 图注 `图x.x 标题` + 紧跟一行**黄色高亮"图提示"关键词**（供你复制去绘图工具出图）。
  - A4、规范页边距、统一主题配色；标题字体写死避免回退到错误字体。
- **细节经真实渲染校验**：有序列表**按小节重置编号**、表格单元格不误缩进、列表缩进收紧等，均用
  LibreOffice 实渲染逐页核对过。

## 用法（在 Claude Code 中）

直接说需求即可触发，例如：

> 帮我写一份智慧水务在线监测平台的解决方案技术建议书，覆盖管网压力流量、水质、二次供水三个场景，直接给我 Word。

skill 工作流：澄清/补全输入 → 选骨架变体 → 用 Markdown 写 `content.md` → 出 docx：

```bash
python3 scripts/build_docx.py --content content.md --out 技术建议书.docx --cover --toc
```

（可选）渲染自检——把成品转成逐页 PNG，肉眼核对真实排版：

```bash
python3 scripts/render_docx.py 技术建议书.docx ./preview
```

## 目录结构

```
SKILL.md                      # skill 主文件（触发描述 + 工作流）
references/
  document-structure.md       # 章节骨架与变体裁剪
  writing-patterns.md         # 各段落写法范式 + 去具体化风格范例
  style-guide.md              # 字体/间距/页面/配色/表格/图表编号完整规范
scripts/
  build_docx.py               # content.md → .docx（唯一格式事实源 SPEC）
  render_docx.py              # .docx → 逐页 PNG（渲染自检）
evals/evals.json              # 触发与产出评测用例
CHANGELOG.md
```

## 依赖

- Python 3 + [`python-docx`](https://pypi.org/project/python-docx/)
- 渲染自检需 `libreoffice` + `poppler-utils`（`pdftoppm`）

## 说明

- 图片以 `图x.x 标题` 文本占位 + 黄色"图提示"关键词行，由人后续用绘图工具生成插入；本 skill 只产出文字。
- 不确定的型号/参数以 `〔…〕` 或"（可替换）"标注，**不杜撰为真实承诺**。
- 排版规范集中在 `scripts/build_docx.py` 顶部的 `SPEC` 与 `references/style-guide.md`，二者保持一致。
