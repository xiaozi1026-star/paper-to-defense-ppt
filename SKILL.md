---
name: paper-to-defense-ppt
description: >-
  Quality-gated Agent Skill and CLI orchestrator that turns academic papers
  (.pdf / .tex / .docx / .md) into 100% natively editable defense/conference
  PowerPoint decks (.pptx) plus Single-Source-of-Truth (SSOT) speaker notes and
  printable Word (.docx) verbatim scripts. Stands on pinned commits of
  hugohe3/ppt-master, Hasasasa/claude-skill-html-to-pptx, and
  zarazhangrui/frontend-slides, enforcing lossless PDF figure extraction,
  institutional .pptx template inheritance, a 1-slide prototype gate, shared SVG
  primitives for parallel workers, CSS/scale-aware char-weighted typography gates,
  and LaTeX/rounding-aware cross-disciplinary metric audits.
---

# Paper-to-Defense-PPT (`paper-to-defense-ppt`)

## Overview

本 Skill 定位为**面向高规格学术答辩与会议 Oral 的智能体门禁规程与确定性校验编排层**，站在三个经过 Commit SHA 锁定的 MIT 开源项目肩膀上协同工作：
- **[`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)**：负责 `1280×720` 结构化 SVG 转原生 DrawingML 形状/连接符/OMML 公式、高校官方 `.pptx` 母版继承（`pptx_template_import.py`）以及论文矢量图与三线表抽取（`pdf_to_md.py --render-vector-figures`）；
- **[`Hasasasa/claude-skill-html-to-pptx`](https://github.com/Hasasasa/claude-skill-html-to-pptx)**：负责以网格卡片为主的 `1920×1080` HTML5/CSS 幻灯片转原生可编辑 `.pptx` 及 Chromium/PowerPoint 双栏视觉比对（`--engine html`）；
- **[`zarazhangrui/frontend-slides`](https://github.com/zarazhangrui/frontend-slides)**：提供非模板化的学术编辑部与瑞士网格视觉预设（`list-presets`）。

在此基础上，[`scripts/defense_deck_toolkit.py`](scripts/defense_deck_toolkit.py) 补齐了答辩场景特有的五项确定性工程闭环：**原论文内嵌子图无损提取、单一讲稿源（SSOT）自动双向派生 PPT 备注与打印版 `.docx`、共享组件原语防并行拼盘、含 CSS/`transform` 缩放的字符加权字号审查，以及兼容 LaTeX `\input{}` 与四舍五入口径的跨学科指标核对**。

---

## Adaptability Boundaries（适用范围与主动分流边界）

- **核心适用场景**：`5–45 分钟` 理工、医农、人文社科开题/中期/学位论文答辩、项目评审与学术会议 Oral，需要产出 **100% PowerPoint 原生可编辑 `.pptx`**、继承院校母版或统一学术色板，并配套脱稿讲稿与问答备询页。
- **主动分流边界**：
  1. **50+ 页全屏多行数学定理与矩阵推导** → 直接推荐使用原生 LaTeX **`Beamer`** 或 **`Typst (touying)`**；
  2. **需要现场运行代码或交互式前端图表（D3 / WebGL）** → 推荐使用 **`Slidev`** 或 **`Quarto (Reveal.js)`**；
  3. **尚无真实实验或实证数据的早期构想** → 严守**零幻觉底线（Zero-Hallucination Policy）**：仅绘制研究设计、系统架构或理论假说框图，绝不编造实验精度、延迟、风险比或回归显著性。

---

## Step 0：前置输入资料检查（原稿全程只读锁定）

1. **核心真值主文档（必需）**：已定稿的论文或报告（支持多文件 `.tex` 递归展开 `\input{}`、`.pdf`、`.docx`、`.md`），全程**只读不改**。
2. **汇报赛制与时长上限（必需）**：对照 [authoritative-pacing-and-benchmarks.md](references/authoritative-pacing-and-benchmarks.md) 设定净语速、总词/字数、正片页数与 `2–5` 页不计时的附录备询页（Backup Slides）。
3. **团队分工与事实红线（合作课题必需）**：明确实验平台/基础数据采集与汇报人独立核心贡献的边界，缺失时先向用户确认。
4. **过程视觉资产与官方母版（推荐）**：原论文 PDF（用于无损提取内嵌架构图/实验曲线图）、分析代码及院校官方 `.pptx` 模板（如有）。

---

## Unified CLI Orchestrator（`scripts/defense_deck_toolkit.py`）

脚本顶部已完整声明 PEP 723 依赖（含 `pymupdf`、`python-docx`、`python-pptx`、`Pillow`、`PyYAML`、`XlsxWriter`、`skia-pathops`、`uharfbuzz`），支持 `uv run` 零配置隔离运行；自动拉取上游引擎时默认校验**固定 Commit SHA** 保障供应链可复现：

```bash
TOOLKIT="<path-to-this-skill>/scripts/defense_deck_toolkit.py"

# 1. 探测本机引擎，缺失时按锁定 Commit SHA 并行浅拉取
uv run "$TOOLKIT" ensure-engines --engines all --output "<work_dir>/validation/engines.json"

# 2. 列出内置三大学科色板与 frontend-slides 视觉预设
uv run "$TOOLKIT" list-presets --output "<work_dir>/validation/presets.json"

# 3. 无损提取原论文内嵌子图 + 调用 pdf_to_md.py 抽取矢量图与 Markdown 表格 + 扫描代码标识符指纹
uv run "$TOOLKIT" extract-pdf-manifest \
  --pdf "<paper_or_supplement.pdf>" --pages "all" --dpi 240 \
  --extract-tables-and-vectors \
  --out-dir "<work_dir>/extracted_assets" \
  --output "<work_dir>/validation/pdf_manifest.json"

# 4. 初始化 16:9 项目 + 生成共享组件原语 (primitives/design_tokens.json & slide_skeleton.svg) + 可选导入学校官方母版
uv run "$TOOLKIT" init-project \
  --name "defense_deck" --dir "<work_dir>" --palette academic-navy \
  [--template "<university_official_template.pptx>"] \
  --output "<work_dir>/validation/init_report.json"

# 5. 一键编译（支持 --engine svg 或 --engine html）+ 单一讲稿源 SSOT 自动派生备注与打印版 Word + 真机视觉质检
uv run "$TOOLKIT" compile-deck \
  --engine svg \
  --project-dir "<project_dir>" \
  [--template "<university_official_template.pptx>"] \
  --script-md "<speech_script.md>" \
  --script-docx "<speech_script.docx>" \
  --visual-qa \
  --output "<final_deck.pptx>" \
  --report "<work_dir>/validation/compile_report.json"

# 6. 跨学科四端真值核对（支持 .tex 递归展开、四舍五入/百分比等价换算，样本量或核心指标失配直接阻断返回 exit 1）
uv run "$TOOLKIT" audit-consistency \
  --ground-truth "<paper_main.tex_or_docx>" \
  --pptx "<final_deck.pptx>" \
  --script-docx "<speech_script.docx>" \
  --forbid "<按当前学科与项目动态提炼的不当词>" \
  --require "<主文档锁定的核心术语或分工边界词>" \
  --output "<work_dir>/validation/consistency_audit.json"
```

---

## Six-Stage Quality-Gated Workflow（六阶段标准执行规程）

### Stage 1：原论文图表无损提取与学科语境锁定
1. 运行 `extract-pdf-manifest --extract-tables-and-vectors`，优先直接复用 `embedded_figures/` 下无损提取的原论文架构图、消融曲线图与转换好的三线表数据，**禁止用简陋手绘方块替代原论文精密科研配图**；同时核对每页 `top_identifiers` 防止跨课题素材串台。
2. 若用户提供了学校/会议官方 `.pptx` 模板，运行 `import-template`（或在 `init-project --template` 中传入）提取官方主题色值与母版占位结构。
3. 核实当前学科的评价语境（如计算机/AI 学科称 `CCF-A / 顶会 / Oral` 符合会议集出版惯例；经管、医农、人文、生化环材等期刊导向学科则称 `高水平国际学术年会 / 分论坛报告`）。

### Stage 2：秒级配速大纲门禁（Outline Gate — **必停等用户确认**）
1. 按 [authoritative-pacing-and-benchmarks.md](references/authoritative-pacing-and-benchmarks.md) 预留 `8%–10%` 安全缓冲，确定净字/词数、正片页数与附录备询页，输出每页核心断言标题（Action Title）、视觉证据来源（指向 `embedded_figures/` 具体原图或表号）与口播秒数。
2. **门禁**：大纲获用户确认前，不生成任何幻灯片。

### Stage 3：单页最高难度样板试制门禁（1-Slide Prototype Gate — **必停等用户确认**）
1. 选择编译路由：含复杂机制拓扑图、原生 OMML 数学方程或需继承高校 `.pptx` 母版时选 `--engine svg`（`ppt-master`）；纯现代网格卡片/多栏对比页可选 `--engine html`（`html-to-pptx`）。
2. 挑全片最复杂的一页先行试制 **1 页原生 `.pptx` + `visual-qa` 渲染实拍图 + 该页单源讲稿片段**，严格执行 [projection-typography-and-palettes.md](references/projection-typography-and-palettes.md)（`1280×720 SVG px × 0.75 = PPT pt`：断言主标题 `33–36 px`、模块标题 `24–26 px`、字符加权正文中位数 `≥ 18 px`、页脚硬底线 `≥ 14 px`）。
3. **门禁**：样板页实拍图与讲稿获批后，将色板、圆角、线宽与坐标网格锁入 `<project_dir>/primitives/design_tokens.json` 与 `slide_skeleton.svg`。

### Stage 4：基于共享原语的并行分页与单一讲稿源编译（SSOT Build）
1. **防拼盘并行编写**：若拆分多个子智能体并行编写不同章节幻灯片，所有 Worker **必须复制 `<project_dir>/primitives/slide_skeleton.svg` 的顶栏、底栏与卡片几何参数**，严禁各自拍脑袋定边距与字重。
2. **单一讲稿源（SSOT）铁律**：**全程只编写并维护唯一一份 `<speech_script.md>`**（遵循 [speech-and-qa-playbook-spec.md](references/speech-and-qa-playbook-spec.md)，用 `### P01 | 标题` 标记每页，内含 `【手势/停顿提示】` 与末尾 `## Part II: Q&A`），**不要手工重复写 `notes/total.md`**！
3. 执行 `compile-deck --script-md <speech_script.md> --script-docx <speech_script.docx> --visual-qa`：脚本自动从同一份讲稿剥离舞台提示注入 PPT 备注栏，同时导出带舞台提示与问答手册的讲台打印版 `.docx`。

### Stage 5：三重交付门禁核验
1. **字号与几何门禁**：确认 `compile_report.json` 中 `audit-typography`（含 CSS `<style>`、`transform="scale"` 折算与字符数加权中位数检查）及底层引擎几何检查全部 `0` 违规；
2. **真机视觉巡检**：逐张检视 `visual-qa` 导出的 `contact_sheet_*.png`（或 HTML 模式的 `slide_NN_compare.png` 双栏对比图），修复任何文字越界、遮挡或孤字折行；
3. **跨学科四端真值门禁**：运行 `audit-consistency`，确认 `N / n / mAP / F1 / NDCG / AUROC / Acc / HR / RMSE` 等核心锚点与主文档精确或四舍五入等价对齐，退出码为 `0` 后交付。
