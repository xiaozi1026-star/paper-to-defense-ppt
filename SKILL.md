---
name: paper-to-defense-ppt
description: >-
  Quality-gated Agent Skill and CLI orchestrator (v1.0) that turns academic
  papers (.pdf / .tex / .docx / .md) into 100% natively editable defense or
  conference PowerPoint decks (.pptx) plus Single-Source-of-Truth (SSOT) speaker
  notes and printable Word (.docx) verbatim scripts. Stands on pinned commits of
  hugohe3/ppt-master, Hasasasa/claude-skill-html-to-pptx, and
  zarazhangrui/frontend-slides, enforcing raster + LaTeX vector figure extraction,
  OOXML institutional .pptx Slide Master grafting, a 1-slide prototype gate,
  shared SVG primitives, descendant-CSS/scale/XML-tail typography gates, and
  2D table row-attribution truth checks.
---

# Paper-to-Defense-PPT (`paper-to-defense-ppt`)

## Overview

本 Skill 定位为**面向严肃学术答辩与会议 Oral 的智能体门禁规程与确定性校验编排层（v1.0）**，站在经过 Commit SHA 锁定的成熟开源项目肩膀上协同工作：
- **[`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)**：负责 `1280×720` 结构化 SVG 转原生 DrawingML 形状/连接符/OMML 公式、`.pptx` 母版解析（`pptx_template_import.py` / `mirror_template_materialize.py`）及全文 Markdown 表格抽取（`pdf_to_md.py`）；
- **[`Hasasasa/claude-skill-html-to-pptx`](https://github.com/Hasasasa/claude-skill-html-to-pptx)**：负责 `1920×1080` HTML5/CSS 网格卡片幻灯片转原生可编辑 `.pptx`（`--engine html`，与 SVG 模式共享对等字号与视觉质检门禁）；
- **[`zarazhangrui/frontend-slides`](https://github.com/zarazhangrui/frontend-slides)**：提供非模板化的学术编辑部与瑞士网格视觉预设（`list-presets`）；
- **`PyMuPDF` 原生引擎**：基于 `page.cluster_drawings()` + 邻近坐标轴标签吸收（`get_text("blocks")`）高分提取 LaTeX 纯矢量插图，并通过 `page.find_tables()` 解析纯 PDF 论文中的二维数据表。

---

## Adaptability Boundaries（适用范围与主动分流边界）

- **核心适用场景**：`5–45 分钟` 理工、医农、人文社科开题/中期/学位论文答辩、项目评审与学术会议 Oral，需要产出 **100% PowerPoint 原生可编辑 `.pptx`**、继承院校官方 `.pptx` 母版或统一学术色板，并配套脱稿讲稿与问答备询页。
- **主动分流边界**：
  1. **50+ 页全屏多行数学定理与矩阵推导** → 直接推荐使用原生 LaTeX **`Beamer`** 或 **`Typst (touying)`**；
  2. **需要现场运行代码或浏览器实时交互图表（D3 / WebGL）** → 推荐使用 **`Slidev`** 或 **`Quarto (Reveal.js)`**；
  3. **尚无真实实验或实证数据的早期构想** → 严守**零幻觉底线（Zero-Hallucination Policy）**：仅绘制研究设计、系统架构或理论假说框图，绝不编造实验精度、延迟、风险比或回归显著性。

---

## Step 0：前置输入资料检查（原稿全程只读锁定）

1. **核心真值主文档（必需）**：已定稿的论文或报告（支持 `.pdf` 原生 `find_tables()` 抽表、多文件 `.tex` 递归展开 `\input{}` 与 `\multicolumn`、`.docx`、`.md`），全程**只读不改**。
2. **汇报赛制与时长上限（必需）**：对照 [authoritative-pacing-and-benchmarks.md](references/authoritative-pacing-and-benchmarks.md) 设定净语速、总词/字数、正片页数与 `2–5` 页不计时的附录备询页（Backup Slides）。
3. **团队分工与事实红线（合作课题必需）**：明确实验平台/基础数据采集与汇报人独立核心贡献的边界，缺失时先向用户确认。
4. **过程视觉资产与官方母版（推荐）**：原论文 PDF（用于提取位图与 LaTeX 矢量图）、分析代码及院校官方 `.pptx` 模板（如有）。

---

## Unified CLI Orchestrator（`scripts/defense_deck_toolkit.py`）

脚本顶部已完整声明 PEP 723 依赖（含 `pymupdf`、`python-docx`、`python-pptx`、`Pillow`、`PyYAML`、`XlsxWriter`、`skia-pathops`、`uharfbuzz`、`lxml`、`fonttools`），支持 `uv run` 零配置隔离运行；自动拉取上游引擎时校验**实测 Git HEAD 与固定 Commit SHA**：

```bash
TOOLKIT="<path-to-this-skill>/scripts/defense_deck_toolkit.py"

# 1. 探测本机引擎真实 Git SHA，缺失时按锁定 Commit SHA 并行浅拉取
uv run "$TOOLKIT" ensure-engines --engines all --output "<work_dir>/validation/engines.json"

# 2. 双通道提取原论文配图：无损位图 (embedded_figures/) + 带坐标轴标题的 LaTeX 矢量图 (vector_figures/) + 三线表
uv run "$TOOLKIT" extract-pdf-manifest \
  --pdf "<paper_or_supplement.pdf>" --pages "all" --dpi 240 \
  --extract-tables-and-vectors \
  --out-dir "<work_dir>/extracted_assets" \
  --output "<work_dir>/validation/pdf_manifest.json"

# 3. 初始化 16:9 项目 + 生成共享原语 (primitives/)；传入 --template 时自动生成透明防遮挡骨架并记忆母版路径
uv run "$TOOLKIT" init-project \
  --name "defense_deck" --dir "<work_dir>" --palette academic-navy \
  [--template "<university_official_template.pptx>"] \
  --output "<work_dir>/validation/init_report.json"

# 4. 独立运行字号与字密门禁（同时支持 --svg-dir 1280x720 SVG 目录或 --html-input 1920x1080 HTML 课件）
uv run "$TOOLKIT" audit-typography \
  --svg-dir "<project_dir>/svg_output" \
  --output "<work_dir>/validation/typography_audit.json"

# 5. 一键编译（--engine svg|html 对等门禁）+ OOXML 官方母版无损挂载 + SSOT 单源讲稿双向派生 + 真机视觉质检
uv run "$TOOLKIT" compile-deck \
  --engine svg \
  --project-dir "<project_dir>" \
  --script-md "<speech_script.md>" \
  --script-docx "<speech_script.docx>" \
  --visual-qa \
  --output "<final_deck.pptx>" \
  --report "<work_dir>/validation/compile_report.json"

# 6. 四端真值与二维表格行归属门禁（拦截无等号单元格篡改、跨行张冠李戴与非百分数伪匹配，失配直接返回 exit 1）
uv run "$TOOLKIT" audit-consistency \
  --ground-truth "<paper_main.pdf_or_tex_or_docx>" \
  --pptx "<final_deck.pptx>" \
  --script-docx "<speech_script.docx>" \
  --forbid "<按当前学科与项目动态提炼的不当词>" \
  --require "<主文档锁定的核心术语或分工边界词>" \
  --output "<work_dir>/validation/consistency_audit.json"
```

---

## Six-Stage Quality-Gated Workflow（六阶段标准执行规程）

### Stage 1：原论文位图/矢量图双通道提取与学科语境锁定
1. 运行 `extract-pdf-manifest`（推荐附带 `--extract-tables-and-vectors`），同时检查输出目录下的 **`extracted_assets/embedded_figures/`（无损位图）** 与 **`extracted_assets/vector_figures/`（含完整横纵坐标轴标签的 LaTeX / TikZ / Matplotlib 矢量图）**，优先将原论文真实科研配图嵌入幻灯片，**严禁手画简陋方块替代论文原图**；同时核对 `top_identifiers` 防止多课题附件混贴。
2. 若用户提供了学校/会议官方 `.pptx` 母版，在 `init-project --template <school.pptx>` 中传入：工具会自动扫描母版顶栏校徽与底栏高度下移 `safe_zone`、将 `primitives/slide_skeleton.svg` 设为**透明叠加层（`data-template-overlay="true"`）**，并在 `compile-deck` 时将编译好的原生图形与备注无损移植到学校原装 OOXML `Slide Master` 之上。
3. 核实目标学科评价语境（如计算机/AI 学科称 `CCF-A / 顶会 / Oral` 符合会议集出版惯例；经管、医农、人文、生化环材等期刊导向学科则称 `高水平国际学术年会 / 分论坛报告`）。

### Stage 2：秒级配速大纲门禁（Outline Gate — **必停等用户确认**）
1. 按 [authoritative-pacing-and-benchmarks.md](references/authoritative-pacing-and-benchmarks.md) 预留 `8%–10%` 安全缓冲，确定净字/词数、正片页数与附录备询页，输出每页核心断言标题（Action Title）、视觉证据来源（指向 `embedded_figures/` 或 `vector_figures/` 具体原图及表号）与口播秒数。
2. **门禁**：大纲获用户确认前，不生成任何幻灯片。

### Stage 3：单页最高难度样板试制门禁（1-Slide Prototype Gate — **必停等用户确认**）
1. 选择编译路由：含复杂机制拓扑图、原生 OMML 数学方程或需挂载学校 `.pptx` 母版时选 `--engine svg`；纯现代网格对比卡片页可选 `--engine html`。
2. 挑全片最复杂的一页先行试制 **1 页原生 `.pptx` + `visual-qa` 渲染实拍图 + 该页单源讲稿片段**，严格执行 [projection-typography-and-palettes.md](references/projection-typography-and-palettes.md)（SVG `1280×720` 按 `×0.75` 折算，HTML `1920×1080` 按 `×0.5` 折算：断言主标题 `25–27 pt`、模块标题 `18–19.5 pt`、字符加权正文中位数 `≥ 13.5 pt`、页脚绝对底线 `≥ 10.5 pt`）。
3. **门禁**：样板页实拍图与讲稿获批后，锁定 `<project_dir>/primitives/design_tokens.json` 与 `slide_skeleton.svg`。

### Stage 4：基于共享原语的并行分页与单一讲稿源编译（SSOT Build）
1. **防拼盘并行编写**：若拆分多个子智能体并行编写不同章节幻灯片，所有 Worker **必须复制 `<project_dir>/primitives/slide_skeleton.svg` 的坐标安全区与几何参数**（母版模式下严禁自行补画全屏不透明背景矩形）。
2. **单一讲稿源（SSOT）铁律**：**全程只维护唯一一份 `<speech_script.md>`**（遵循 [speech-and-qa-playbook-spec.md](references/speech-and-qa-playbook-spec.md)），**不要手工重复维护 `notes/total.md`**。
3. 执行 `compile-deck --script-md <speech_script.md> --script-docx <speech_script.docx> --visual-qa`，自动完成前置门禁、OOXML 母版挂载、PPT 纯净备注注入、讲台打印版 `.docx` 导出与实拍拼图生成。

### Stage 5：三重交付门禁核验
1. **全死角字号与几何门禁**：确认 `audit-typography`（覆盖后代 CSS 选择器 `.card text`、祖先 `scale()/matrix()` 缩放、XML `child.tail` 闭合后文本与字符加权中位数）及底层引擎几何检查全部 `0` 违规；
2. **真机视觉巡检**：逐张查看 `visual-qa` 生成的 `contact_sheet_*.png`，确认校徽顶栏无遮挡、文字无越界、坐标轴标签完整；
3. **二维表格与跨学科四端真值门禁**：运行 `audit-consistency`，确认无不当行话、无无等号表格单元格错数、无跨行指标张冠李戴（`row_attribution_swaps = []`），退出码为 `0` 后正式交付。
