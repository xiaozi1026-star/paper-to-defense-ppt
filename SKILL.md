---
name: paper-to-defense-ppt
description: >-
  End-to-end quality-gated workflow and unified CLI orchestrator for high-stakes
  academic presentations and defenses (本硕博开题/中期/毕业答辩、成果替代答辩、学术年会 Oral、项目评审与组会).
  Auto-discovers or bootstraps upstream MIT slide engines (hugohe3/ppt-master,
  html-to-pptx, frontend-slides) on demand, and enforces ground-truth auditing,
  duration-calibrated outline sign-off, a 1-slide large-type prototype gate
  (SVG px × 0.75 = PPT pt), parallel multi-agent slide authoring, 100% native
  editable PPTX compilation with embedded speaker notes, printable Word (.docx)
  verbatim scripts + Q&A playbooks, cross-platform raster visual QA, and 4-way
  terminology/statistic consistency checks.
---

# Paper-to-Defense-PPT (`paper-to-defense-ppt`)

## Overview

本 Skill 面向**本硕博开题/中期/毕业论文答辩、成果替代答辩、国内外学术会议 Oral 汇报、科研项目评审及高规格组会**，提供从真值审计到讲台打印稿的六阶段闭环流水线。

用户只需调用这一个 Skill，内置统一编排器 [`scripts/defense_deck_toolkit.py`](scripts/defense_deck_toolkit.py) 会在需要时**自动探测或按需拉取（`git clone --depth 1`）底层 MIT 开源幻灯片引擎**（`hugohe3/ppt-master`、`Hasasasa/claude-skill-html-to-pptx`、`zarazhangrui/frontend-slides`），并以多线程并行执行几何门禁、投影大字号审查、原生可编辑 `.pptx` 编译、跨平台实拍缩略图拼表与讲台打印版 `.docx` 逐字稿导出。

---

## Adaptability Boundaries（适用范围与边界路由）

- **核心适用场景**：`5–45 分钟` 严肃学术汇报与答辩，要求产出 **100% PowerPoint 原生可编辑形状/连接符/公式（`.pptx`）**、严格忠于原论文统计数值，并配套演讲者备注、脱稿演练讲稿与问答备询页。
- **主动分流边界（遇到以下需求请直接推荐对应工具）**：
  1. **超长纯数学推导课件（50+ 页全屏多行矩阵与定理证明）** → 推荐原生 LaTeX **`Beamer`** 或 **`Typst (touying)`**；
  2. **需要现场运行代码或浏览器实时交互可视化（D3 / WebGL）** → 推荐 **`Slidev`**、**`Quarto (Reveal.js)`** 或 **`Marp`**；
  3. **尚无真实实验/实证数据的早期空想请求** → 严守**零幻觉底线（Zero-Hallucination Policy）**：只绘制研究设计、技术路线与理论假说框图，绝不编造实验指标、回归系数或显著性星号。

---

## Step 0：前置输入资料检查（原文件全程只读锁定）

动笔前先清点工作区输入资料（**严禁修改或覆盖用户的任何原始定稿文档**）：

1. **核心真值主文档（必需）**：已定稿的论文、学位论文或答辩报告书（`.docx` / `.pdf` / `.tex` / `.md`），作为样本量（`N`）、实验指标、回归系数与规范术语的唯一真值基准。
2. **汇报赛制与时长上限（必需）**：陈述时长与提问时长（对照 [authoritative-pacing-and-benchmarks.md](references/authoritative-pacing-and-benchmarks.md) 确定净语速、逐字稿字数与页数预算）及评审打分维度。
3. **团队分工与事实红线（合作研究必需）**：明确哪些工作由前期团队或合作者完成（如历史数据采集、平台搭建、合作者代为参会宣读）、哪些由汇报人独立完成。若边界不明，先向用户提问确认，绝不自行脑补。
4. **一手过程与视觉证据包（强烈推荐）**：论文高清原图、采样/架构图、真实分析代码（`.py` / `.R` / `.do`）、外审回复信（`Response Letter`）或立项/获奖证书。

---

## Auto-Bootstrapped Open-Source Engines（按需自动拉起的开源引擎）

无需用户手动安装第三方仓库，`scripts/defense_deck_toolkit.py` 按「环境变量 → 本机已有技能目录 → `~/.cache/paper-to-defense-ppt/engines/` 自动浅克隆」顺序自动就绪以下开源组件：

| 引擎标识 | 上游开源项目（MIT） | 自动启用时机 |
| :--- | :--- | :--- |
| **`ppt-master`** | [`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master) | **默认主力引擎**：`init-project` 与 `compile-deck` 自动调用，将 `1280×720` 结构化 SVG 编译为 100% 原生 DrawingML 形状、连接线、可编辑 OMML 公式与内嵌演讲者备注 |
| **`html-to-pptx`** | [`Hasasasa/claude-skill-html-to-pptx`](https://github.com/Hasasasa/claude-skill-html-to-pptx) | **轻量网格备选**：当全片仅含 CSS Grid/Flexbox 卡片且无需复杂拓扑连线或 OMML 公式时，通过 `ensure-engines --engines html-to-pptx` 按需拉起 |
| **`frontend-slides`** | [`zarazhangrui/frontend-slides`](https://github.com/zarazhangrui/frontend-slides) | **版式灵感参考**：需要查阅非模板化瑞士网格/学术编辑部视觉预设（`STYLE_PRESETS.md`）时按需拉起 |

---

## Unified CLI Orchestrator（`scripts/defense_deck_toolkit.py`）

脚本内置 PEP 723 依赖声明，可通过 `uv run` 或任意安装了 `pymupdf`、`python-docx`、`python-pptx`、`Pillow`、`PyYAML`、`XlsxWriter` 的 Python `3.10+` 环境运行。所有子命令均将完整结果写入 `--output` / `--report` 文件，校验不通过返回退出码 `1`：

```bash
TOOLKIT="<path-to-this-skill>/scripts/defense_deck_toolkit.py"

# 1. 自动探测或并行克隆底层开源引擎（支持 ppt-master,html-to-pptx,frontend-slides 或 all）
uv run "$TOOLKIT" ensure-engines --engines ppt-master --output "<work_dir>/validation/engines.json"

# 2. 防串台 PDF 高清拆图与代码标识符指纹扫描
uv run "$TOOLKIT" extract-pdf-manifest \
  --pdf "<evidence_or_paper.pdf>" --pages "1-3,12-15" --dpi 250 \
  --out-dir "<work_dir>/images/extracted" --output "<work_dir>/validation/pdf_manifest.json"

# 3. 自动调用 ppt-master 初始化标准 16:9 幻灯片工程目录
uv run "$TOOLKIT" init-project \
  --name "defense_deck" --dir "<work_dir>" --format ppt169 \
  --output "<work_dir>/validation/init_report.json"

# 4. 一键并行门禁 + 原生 PPTX 编译 + 并行真机视觉质检与讲台打印版 Word 导出
uv run "$TOOLKIT" compile-deck \
  --project-dir "<project_dir>" \
  --output "<final_deck.pptx>" \
  --visual-qa \
  --script-md "<speech_script.md>" \
  --script-docx "<speech_script.docx>" \
  --report "<work_dir>/validation/compile_report.json"

# 5. 四端动态学科词表与核心统计量一致性核查
uv run "$TOOLKIT" audit-consistency \
  --ground-truth "<master_paper.docx>" \
  --svg-dir "<project_dir>/svg_output" \
  --pptx "<final_deck.pptx>" \
  --script-docx "<speech_script.docx>" \
  --forbid "<按当前学科与项目动态提炼的不当词>" \
  --require "<主文档锁定的核心术语或分工边界词>" \
  --output "<work_dir>/validation/consistency_audit.json"
```

*(亦可单独调用 `audit-typography`、`visual-qa`、`export-script-docx` 子命令做局部增量复检。)*

---

## Six-Stage Quality-Gated Workflow（六阶段标准执行规程）

### Stage 1：真值锁定与防串台审计（Ground-Truth & Asset Audit）
1. 通读真值主文档，提取样本量、核心实验/回归指标、方法局限与作者贡献边界。
2. 对合并佐证 PDF 运行 `extract-pdf-manifest`，核对 `pdf_manifest.json` 中每页的 `top_identifiers` 代码变量指纹，严防把同课题组其他论文的代码或附表混入当前 PPT。
3. 核实目标学科的学术评价语境（必要时联网检索）：例如计算机/AI 学科以会议集为正式顶级发表载体，称 `CCF-A / 顶会 / Oral` 准确自然；而经管、人文、医农、生化环材等期刊导向学科，学术会议应表述为 `高水平国际学术年会 / 分论坛报告`。

### Stage 2：秒级配速大纲门禁（Outline Gate — **必停等用户确认**）
1. 查阅 [authoritative-pacing-and-benchmarks.md](references/authoritative-pacing-and-benchmarks.md)，按 **`8%–10%` 防超时安全缓冲**与净语速（中文 `185–205 字/分`，英文 `125–135 wpm`）设定总字数、正片页数及 `2–5` 页不计时的附录备询页（Backup Slides）。
2. 输出结构化大纲（含每页编号、完整断言式标题 Action Title、视觉版式、主文档对应章节/图表出处、预计口播秒数）。
3. **门禁**：未经用户确认大纲前，严禁开始绘制任何幻灯片。

### Stage 3：单页最高难度样板试制门禁（1-Slide Prototype Gate — **必停等用户确认**）
1. 运行 `init-project` 初始化工程，挑选大纲中**排版复杂度最高的一页**（通常为含核心方程 + 因果/架构框图 + 视觉证据的方法识别页），先行制作 **1 页原生 `.pptx` + `visual-qa` 渲染实拍图 + 该页配套逐字稿**。
2. 严格执行 [projection-typography-and-palettes.md](references/projection-typography-and-palettes.md) 投影大字号标准（换算公式 `1280×720 SVG px × 0.75 = PowerPoint pt`）：
   - **单行断言主标题（Action Title）**：`33–36 px` SVG（PPT **`25–27 pt` 加粗**，单行结论句）
   - **卡片/模块标题（Card Header）**：`24–26 px` SVG（PPT **`18–19.5 pt` 加粗**）
   - **视觉骨架短语/数据标签（Body）**：`18–21 px` SVG（PPT **`13.5–16 pt`**；**严禁往卡片塞多句长段落**，解释性长句一律下沉到逐字讲稿！）
   - **核心方程 / Hero KPI 大数字**：`32–48 px` SVG（PPT **`24–36 pt`**，原生可编辑数学公式）
   - **底部溯源页脚（Footer）**：`14–16 px` SVG（PPT **`10.5–12 pt`**，全片绝对底线 `14 px`）
3. 如需封面背景或概念插画，调用生图工具时必须声明纯无字约束（`no text, no letters, no numbers, no watermarks`），文字一律用原生矢量叠加。
4. **门禁**：样板页实拍图与逐字稿获用户认可后，锁定全片色板 Hex、页眉页脚骨架与字号档位，进入批量生产。

### Stage 4：并行分页编写与一键原生编译（Parallel Authoring & `compile-deck`）
1. **多智能体并行分页（针对 `≥ 12` 页课件且宿主支持子智能体时）**：严格共享 Stage 3 锁定的色板与页眉页脚模板，按章节切分并行编写无状态单页 SVG：
   - *Worker A*：封面、导览、背景痛点与个人独立贡献页（`01`..`k`）
   - *Worker B*：核心理论机制、识别策略与主实验/回归结果页（`k+1`..`m`）
   - *Worker C*：应用价值、研究局限、附录备询页（`m+1`..`N`）+ `<project_dir>/notes/total.md` 与独立讲稿 `<speech_script.md>`（遵循 [speech-and-qa-playbook-spec.md](references/speech-and-qa-playbook-spec.md)）
2. 运行单条 `compile-deck --visual-qa --script-md ... --script-docx ...` 命令，自动并行完成几何校验、字号审查、原生 `.pptx`（含备注）编译、实拍拼图生成与打印版 `.docx` 讲稿导出。

### Stage 5：三重交付门禁复核（Triple Delivery Gate）
交付前逐一确认三份检验产物全部通过：
1. **`compile_report.json`**：确认 `svg_quality_checker` 与 `typography_audit` 均为 `0` 违规；
2. **`contact_sheet_*.png`（视觉肉眼复核）**：逐页查看 `visual-qa` 生成的真实渲染拼图及复杂单页大图，排查文字撑破卡片、孤字折行或元素遮挡，如有瑕疵立即回调对应 `.svg` 重跑 `compile-deck`；
3. **`consistency_audit.json`**：运行 `audit-consistency`，确认四端（主文档 ↔ SVG ↔ PPT正片/备注 ↔ Word讲稿）无不当跨界行话、无分工越界、核心样本量与统计数值零漂移。

---

## Common Mistakes

1. **忽视 `0.75` 倍坐标缩放导致后排失明**：在 `1280×720` SVG 中写 `12 px`，进入 PowerPoint 后仅 `9 pt`。正文中位字号必须 `≥ 18 px`（`13.5 pt`），页脚严禁低于 `14 px`（`10.5 pt`）。
2. **图稿不分、满屏贴字**：把口播解释全塞进幻灯片卡片。正确分工是画面提供 `3 秒扫读骨架`，口播提供完整因果逻辑与过渡钩子。
3. **合并 PDF 盲拆串台**：跳过 `extract-pdf-manifest` 直接按页截图，容易误嵌其他子课题的代码或附表。
4. **逆向改动用户已定稿论文**：遇到表述出入时，严禁触碰已提交/已过查重的主文档，一律将 PPT 与讲稿向主文档对齐。
