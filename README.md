# Paper-to-Defense-PPT

[![CI](https://github.com/xiaozi1026-star/paper-to-defense-ppt/actions/workflows/ci.yml/badge.svg)](https://github.com/xiaozi1026-star/paper-to-defense-ppt/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](scripts/defense_deck_toolkit.py)
[![Agent Skill](https://img.shields.io/badge/Agent-Claude%20Code%20%7C%20Antigravity%20%7C%20Cursor%20%7C%20Codex-6f42c1.svg)](SKILL.md)

<p align="center">
  <img src="assets/hero_showcase.png" width="100%" alt="Paper-to-Defense-PPT Pipeline: Paper & Vector Assets -> Native Editable PPTX -> SSOT Script & Q&A Armor">
</p>

直接拿通用提示词让大模型把学术论文转成开题、学位答辩或会议 Oral 幻灯片时，常会遇到五个具体问题：一口气盲盒生成 20 页后发现叙事或版式跑偏只能整套重做、`1280×720` 画布下随手写的 `12px` 小字转进 PowerPoint 只剩 `9pt` 导致阶梯教室后排看不清、把论文段落整段搬上屏幕变成“念稿背景板”、舍弃原论文精密的架构图/实验曲线去手画简陋方块，以及幻灯片备注与讲台逐字稿分两份维护导致前后数字打架。

本仓库定位为**面向严肃学术答辩的 Agent Skill 门禁规程与多引擎 CLI 编排流水线**。它不重复造底层 OOXML 序列化的轮子，而是站在经过 **Git Commit SHA 锁定**的三个 MIT 开源项目肩膀上——[`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)（SVG 转原生 DrawingML/OMML、官方 `.pptx` 母版导入与论文矢量图/表格提取）、[`Hasasasa/claude-skill-html-to-pptx`](https://github.com/Hasasasa/claude-skill-html-to-pptx)（HTML5 Flexbox/Grid 转可编辑 `.pptx` 与双栏视觉比对）、[`zarazhangrui/frontend-slides`](https://github.com/zarazhangrui/frontend-slides)（非模板化演示视觉预设），并在 [`scripts/defense_deck_toolkit.py`](scripts/defense_deck_toolkit.py) 中补齐了原论文子图无损提取、单一讲稿源（SSOT）双向派生、共享组件原语、含 CSS/缩放的字符加权字号门禁与跨学科真值核对。

---

## 核心工程机制（v1.0）

1. **锁定 Commit SHA 的双引擎同标准门禁与高校 `.pptx` 母版 OOXML 无损挂载**：
   - `ensure-engines` 校验本机已有引擎目录的真实 `git rev-parse HEAD` 是否匹配 `pinned_sha`；缺失时按固定 Commit SHA 浅拉取，配合顶部 PEP 723 依赖头（脚本与测试套件均内置）支持 `uv run` 零配置运行。
   - `compile-deck` 对 `--engine svg`（`ppt-master`）与 `--engine html`（`html-to-pptx`）执行**完全对等的前置字号/字密门禁与后置 `visual-qa` 越界拼图巡检**。
   - 传入 `--template <school.pptx>` 时，`init-project` 自动识别 `16:9` 或 `4:3` 老旧院系模板比例（`4:3` 自动切换为 `960×720` 画布并在跨比例移植时按 EMU 坐标等比缩放）、扫描学校母版顶栏校徽/底栏装饰高度下移 `safe_zone`、将 `slide_skeleton.svg` 切换为无底色透明叠加层并在 `design_tokens.json` 中持久化绑定母版路径；随后 `compile-deck` 将透明层原生图形、连接符、**递归深拷贝的内嵌 `.xlsx` 数据图表（`c:chart`）**与演讲者备注直接移植到 `<school.pptx>` 原装 `Slide Master` 之上。
2. **原论文位图 + 吸收坐标轴标签的 LaTeX 矢量图双通道提取（`extract-pdf-manifest`）**：
   - 同时通过 PDF `xref` 无损导出内嵌位图（`embedded_figures/`）并调用 `PyMuPDF` 原生 `page.cluster_drawings()` 融合紧邻坐标轴文本块（`get_text("blocks")`，自动吸收 `28pt` 内横纵轴标题与图例并排除 `Figure N:` 图注长段）高分裁剪纯矢量插图（`vector_figures/`）；开启 `--extract-tables-and-vectors` 时联动 `ppt-master` 的 `pdf_to_md.py` 抽取全文三线表。
3. **单一讲稿源（SSOT）自动双向派生（`sync-script` / `compile-deck --script-md`）**：
   - 全程**只维护唯一一份 `speech_script.md`**。编译时脚本自动剥离舞台动作提示与问答章节注入 `.pptx` 演讲者备注栏，同时导出琥珀色斜体标示动作提示的 `12pt` 讲台打印版 `.docx`。
4. **双前置人工确认门禁 + 共享组件原语防拼盘（`init-project`）**：
   - 强制先确认秒级配速大纲，再挑全片最复杂的一页试制 **1 页原生 `.pptx` + `1920×1080` 实拍图 + 单页讲稿**。样板获批后锁入 `primitives/design_tokens.json` 与 `slide_skeleton.svg` 供多子智能体共享。
5. **全选择器/XML `tail` 投影字号审查（`audit-typography`）与全格式二维表格行归属核对（`audit-consistency`）**：
   - 字号审查支持 SVG（`1280×720`，`×0.75`）与 HTML（`1920×1080`，`×0.5`）双画布，完整解析后代 CSS 选择器（`.card text`）、祖先 `scale()/matrix()` 缩放及 XML `child.tail` 文本，按**可见字符数加权中位数**严卡正文下限（`≥ 13.5pt`）与全片底线（`≥ 10.5pt`）。
   - 一致性门禁采用**严格单向百分比换算**（杜绝 `RMSE = 0.25` 误匹配原文整数 `25`），并原生解析 `.pdf`（`page.find_tables()`）、`.tex`（支持 `\input{}` 与 `\multicolumn{k}` 跨列展开）、`.docx` 与 Markdown 的**二维表格单元格与行名归属**——无论是无等号单元格篡改数值，还是把 `Baseline` 行的指标张冠李戴贴到 `Ours` 行，均直接返回退出码 `1` 阻断交付。

---

## 适用边界说明（何时适用 vs. 何时换用其他工具）

- **适用场景**：`5–45 分钟` 本硕博开题、中期、学位答辩、成果替代答辩、项目评审与国内外学术会议 Oral，需要 **100% 原生可编辑 PowerPoint**、严格忠于原论文图表数据并配套脱稿讲稿与问答备询页的场景。
- **能力边界与更优替代**：
  1. **非端到端版面分割算法库**：本仓库是面向 Coding Agent 的工作流门禁与 CLI 编排器，依赖宿主多模态大模型理解论文语义并编排页面，本身并非类似 `PPTAgent` 的独立深度学习模型训练框架。
  2. **50+ 页全屏密集数学定理证明**：整页多行矩阵与引理推导建议直接使用原生 LaTeX **`Beamer`** 或 **`Typst (touying)`**。
  3. **现场运行代码或浏览器实时交互图表（D3 / WebGL）**：静态 `.pptx` 不支持前端实时交互，建议使用 **`Slidev`** 或 **`Quarto (Reveal.js)`**。
  4. **跨平台渲染器差异**：Windows（已安装 Microsoft PowerPoint）下通过 COM 接口做像素级原生实拍；macOS / Linux 下自动降级为 `LibreOffice --headless` + `PyMuPDF` 渲染巡检。

---

## 投喂资料清单（Input Checklist）

调用时在工作区准备以下资料效果最佳（所有原始文件均只读锁定，绝不修改）：

1. **核心真值主文档（必需）**：论文或报告定稿（`.pdf` / `.tex` / `.docx` / `.md`）。
2. **答辩赛制与时长上限（必需）**：陈述上限与提问时长（如“12分钟会议 Oral + 3分钟提问”或“15分钟硕士答辩”）。
3. **个人贡献与事实红线（合作研究必需）**：交代基础平台/数据集采集与汇报人独立核心工作的边界。
4. **原论文 PDF 与实验代码（强烈推荐）**：用于 `extract-pdf-manifest` 无损导出高清原图与核对代码标识符。
5. **院校/会议官方 `.pptx` 母版（可选）**：通过 `--template <school.pptx>` 导入继承官方母版与主题色。

---

## 答辩时长 × 逐字稿字数 × PPT 页数参考标准

综合国际科技传播规范（*PLOS Computational Biology* Bourne 2007; Naegle 2021 的 `~1 min/slide` 认知负荷准则、英文学术报告 **`120–140 wpm`** 净语速）与中文高校答辩实测（扣除翻页、指图引导与公式停顿后，**有效净落稿语速 `180–210 汉字/分钟`**，并预留 **`8%–10%` 防超时缓冲**）：

| 规定陈述上限 | 目标完播时长<br>*(预留 8–10% 缓冲)* | 中文逐字稿净字数<br>*(`185–205 字/分`)* | 英文逐字稿词数<br>*(`125–135 wpm`)* | 建议正片页数<br>*(含封面与致谢)* | 附录备询页<br>*(问答跳转用，不计时)* | 典型场景 |
| :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **5 分钟** | `4分30秒` | **830 – 950 字** | `560 – 620 words` | **6 – 8 页** | `1 – 2 页` | 会议快闪（Lightning Talk）、中期简报 |
| **8 分钟** | `7分15秒` | **1,350 – 1,500 字** | `900 – 980 words` | **9 – 12 页** | `2 页` | 本科毕业答辩、课程专题汇报 |
| **10 分钟** | `9分00秒 – 9分15秒` | **1,700 – 1,950 字** | `1,120 – 1,250 words` | **12 – 15 页** | `2 – 3 页` | 本科优毕/成果替代答辩、奖学金评审 |
| **12 分钟** | `11分00秒` | **2,050 – 2,300 字** | `1,380 – 1,500 words` | **13 – 16 页** | `2 – 3 页` | 国内外学术会议分论坛 Oral（`12+3 min`） |
| **15 分钟** | `13分45秒` | **2,550 – 2,850 字** | `1,720 – 1,880 words` | **17 – 22 页** | `3 – 4 页` | 硕士开题/学位答辩、省部/国家级项目评审 |
| **20 分钟** | `18分15秒` | **3,400 – 3,800 字** | `2,280 – 2,500 words` | **22 – 28 页** | `3 – 5 页` | 硕士学位答辩（长场）、青年学者论坛报告 |
| **30 分钟** | `27分30秒` | **5,100 – 5,700 字** | `3,450 – 3,750 words` | **30 – 40 页** | `5 – 8 页` | 博士学位论文答辩、人才计划答辩 |
| **45 分钟** | `41分00秒` | **7,600 – 8,500 字** | `5,100 – 5,600 words` | **40 – 52 页** | `6 – 10 页` | 博士长场答辩、教职应聘报告（Job Market Talk） |

完整文献依据、章节时长配比与开源 PPT 生态对比见 [`references/authoritative-pacing-and-benchmarks.md`](references/authoritative-pacing-and-benchmarks.md)。

---

## 安装与使用

### 方式一：安装为 Agent Skill

```bash
npx skills add https://github.com/xiaozi1026-star/paper-to-defense-ppt.git
```

或直接克隆到对应智能体的本地技能目录：

```bash
# Claude Code
git clone https://github.com/xiaozi1026-star/paper-to-defense-ppt.git ~/.claude/skills/paper-to-defense-ppt

# Antigravity
git clone https://github.com/xiaozi1026-star/paper-to-defense-ppt.git ~/.gemini/config/skills/paper-to-defense-ppt

# Codex / Cursor / 通用 .agents 目录
git clone https://github.com/xiaozi1026-star/paper-to-defense-ppt.git ~/.agents/skills/paper-to-defense-ppt
```

### 方式二：在 AI 编程助手中调用

```text
请用 paper-to-defense-ppt 准备一套 12 分钟会议 Oral（或 15 分钟学位答辩）的原生可编辑 PPT 与配套讲台打印版逐字稿：
- 真值主文档：./paper.pdf 与 ./main.tex（只读锁定，勿改动原稿）
- 官方母版（可选）：./university_template.pptx
- 团队分工边界：实验基础框架由团队共建，核心模块设计、消融实验与论文执笔由我独立完成
请先无损提取原论文配图并给出秒级配速大纲；我确认后再试制 1 页最高难度样板页校准字号，全程只维护单一讲稿源 speech_script.md。
```

### 方式三：命令行独立流水线

```bash
# 1. 按锁定 Commit SHA 探测或拉取底层开源引擎（ppt-master / html-to-pptx / frontend-slides）
uv run scripts/defense_deck_toolkit.py ensure-engines --engines all --output validation/engines.json

# 2. 无损提取原论文内嵌高清配图 + 矢量图与 Markdown 表格 + 代码标识符指纹
uv run scripts/defense_deck_toolkit.py extract-pdf-manifest \
  --pdf paper.pdf --pages "all" --extract-tables-and-vectors \
  --out-dir extracted_assets --output validation/pdf_manifest.json

# 3. 初始化 16:9 项目、共享原语（primitives/）及可选学校官方 .pptx 母版
uv run scripts/defense_deck_toolkit.py init-project \
  --name defense_run --dir ./workspace --palette academic-navy \
  --output validation/init.json

# 4. 单一讲稿源 SSOT 编译：并行跑几何+字符加权字号门禁 -> 生成带备注原生 PPTX -> 并行跑实拍拼表与打印版 Word 讲稿
uv run scripts/defense_deck_toolkit.py compile-deck \
  --engine svg \
  --project-dir ./workspace/defense_run_ppt169_* \
  --script-md ./speech_script.md \
  --script-docx ./speech_script.docx \
  --visual-qa \
  --output ./final_defense.pptx \
  --report validation/compile_report.json

# 5. 跨学科四端真值核对（支持 .tex \input 展开、四舍五入等价换算与核心指标失配阻断）
uv run scripts/defense_deck_toolkit.py audit-consistency \
  --ground-truth ./main.tex \
  --pptx ./final_defense.pptx \
  --script-docx ./speech_script.docx \
  --output validation/consistency_audit.json
```

---

## 目录结构

```text
paper-to-defense-ppt/
├── SKILL.md                                           # Agent 六阶段门禁规程、双引擎路由与单源讲稿说明
├── scripts/
│   └── defense_deck_toolkit.py                        # 十一子命令 CLI（SHA锁定拉取、母版导入、无损抠图、SSOT讲稿、加权字号与跨学科核对）
├── references/
│   ├── authoritative-pacing-and-benchmarks.md         # 5–45 分钟中英双语语速字数页数标准、文献依据与开源生态对比
│   ├── projection-typography-and-palettes.md          # 1280×720 SVG→PPT 投影字号换算规范与三套通用学科色板
│   └── speech-and-qa-playbook-spec.md                 # 单一讲稿源（SSOT）双向派生规范与跨学科四步法追问模板
└── tests/
    └── test_toolkit_suite.py                          # 覆盖 CSS/Scale 字号绕过拦截、无损抠图、LaTeX四舍五入核对与 compile-deck 端到端集成测试
```

---

## 致谢与开源参考

- **底层幻灯片编译与预设开源引擎**：[`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)、[`Hasasasa/claude-skill-html-to-pptx`](https://github.com/Hasasasa/claude-skill-html-to-pptx)、[`zarazhangrui/frontend-slides`](https://github.com/zarazhangrui/frontend-slides)
- **相关学术演示系统与技能参考**：[`anthropics/skills`](https://github.com/anthropics/skills) (`skills/pptx`)、[`Gabberflast/academic-pptx-skill`](https://github.com/Gabberflast/academic-pptx-skill)、[`M1n-n9/academic-ppt-master`](https://github.com/M1n-n9/academic-ppt-master)、[`icip-cas/PPTAgent`](https://github.com/icip-cas/PPTAgent)
- **科学传播与认知负荷规范参考**：Michael Alley (*The Craft of Scientific Presentations*, Penn State Assertion-Evidence Framework)、Kristen M. Naegle (*PLOS Computational Biology*, 2021, `10.1371/journal.pcbi.1009554`)、Philip E. Bourne (*PLOS Computational Biology*, 2007, `10.1371/journal.pcbi.0030077`) 及 IEEE / ACS 会议投影可读性指南

## License

[MIT License](LICENSE)
