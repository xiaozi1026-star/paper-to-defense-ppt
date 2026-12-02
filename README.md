# Paper-to-Defense-PPT

[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](scripts/defense_deck_toolkit.py)
[![Agent Skill](https://img.shields.io/badge/Agent-Claude%20Code%20%7C%20Antigravity%20%7C%20Cursor%20%7C%20Codex-6f42c1.svg)](SKILL.md)

直接拿通用提示词让大模型生成学位答辩、开题考核或学术会议 Oral 幻灯片时，常会遇到五个具体麻烦：一口气盲盒生成 20 页后发现版式跑偏只能推倒重来、`1280×720` 画布下随手写的 `12px` 小字转进 PowerPoint 只剩 `9pt` 导致教室后排根本看不清、把论文段落原样搬上屏幕变成“念稿背景板”、多份课题材料混放时把其他子课题的代码或表格张冠李戴，以及只给幻灯片却缺少配套逐字讲稿与评委问答预案。

因此做了这套面向高规格学术汇报的**门禁化编排 Skill 与命令行校验流水线**。用户只需调用这一个 Skill，内置脚本 [`scripts/defense_deck_toolkit.py`](scripts/defense_deck_toolkit.py) 会在需要时**自动探测或按需并行拉取（`git clone --depth 1`）底层 MIT 开源幻灯片引擎**（[`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)、[`Hasasasa/claude-skill-html-to-pptx`](https://github.com/Hasasasa/claude-skill-html-to-pptx)、[`zarazhangrui/frontend-slides`](https://github.com/zarazhangrui/frontend-slides)），强制跑通「真值防串台审计 → 秒级配速大纲确认 → 1页最高难度大字号样板试制 → 多线程并行门禁与 100% 原生可编辑 `.pptx` 编译 → 跨平台实拍质检 + 讲台打印版 `.docx` 逐字稿与四端一致性核对」全闭环。

---

## 核心机制与五项改进

1. **按需自动拉起开源引擎 + 多线程并行编译（`ensure-engines` / `compile-deck`）**：
   - 运行时优先复用本机已有引擎目录（环境变量、`~/.ppt-studio/engines`、`~/.claude/skills`、`~/.agents/skills`、`~/.gemini/config/skills`）；若新机器尚未安装，自动向 `~/.cache/paper-to-defense-ppt/engines/` 并行浅克隆所需开源仓库并校验许可证完整性，无需用户手动配环境。
   - 编译阶段通过线程池并行执行 `ppt-master` 几何重叠检查与投影字号审查；生成 `.pptx`（自动注入每页演讲者备注）后，再并行触发真机光栅化缩略图拼表（`visual-qa`）与讲台打印版 Word 逐字稿编译（`export-script-docx`）。
   - 对于 12 页以上的中长篇汇报，支持在单页样板锁定色板与页眉页脚规范后，切分多个子智能体并行编写不同章节的单页 SVG。
2. **双前置人工确认门禁（大纲配速门禁 → 单页高难样板门禁）**：
   - 先锁死精确到秒的单页配速大纲；获批后只挑全片最难排的一页（含核心方程 + 因果/架构框图 + 视觉证据）试制 **1 页原生 `.pptx` + `1920×1080` 渲染实拍图 + 配套口播逐字稿**，确认字号、留白与审美风格后再铺开全片，避免整套返工。
3. **投影视距字号硬下限 + 图稿分离（`audit-typography`）**：
   - 严格按 `1280×720 SVG px × 0.75 = PowerPoint pt` 换算：断言主标题 `33–36 px`（`25–27 pt` 加粗）、模块标题 `24–26 px`（`18–19.5 pt` 加粗）、正文中位字号硬下限 `18 px`（`13.5 pt`）、全片溯源页脚绝对底线 `14 px`（`10.5 pt`），低于阈值直接阻断报错。
   - 画面只保留 **3 秒可扫读的视觉骨架与数据锚点**，完整推导解释与页间过渡句全部下沉至 PowerPoint 备注栏与打印版 `.docx` 逐字稿（自动把 `【手势/停顿提示】` 渲染为琥珀色斜体，与 `12pt` 正式口播词区分开）。
4. **合并 PDF 变量指纹防串台审计（`extract-pdf-manifest`）**：
   - 从补充材料或合并 PDF 拆解高清原图时，同步提取每页文本摘要与高频英文变量/函数标识符清单，嵌入幻灯片前先核对代码变量归属，避免跨论文素材误贴。
5. **动态学科语境对齐 + 四端真值一致性核对（`audit-consistency`）**：
   - 用户的原论文/报告书全程**只读锁定**；Agent 在 Stage 1 先核实目标学科的学术评价惯例（例如计算机/AI 学科以会议集为正式顶级发表载体，称 `CCF-A / 顶会` 属规范共识；而经管、人文、医农、生化环材等期刊导向学科，学术会议应表述为 `高水平国际学术年会 / 分论坛报告`）及团队分工红线，动态生成当前项目的核查词表，交叉扫描 **主文档 ↔ SVG 源码 ↔ PPT 正片与备注 ↔ Word 逐字稿** 四端术语与样本量（`N`）零漂移。

---

## 适用边界说明（何时适用 vs. 何时换用其他工具）

- **适用场景**：`5–45 分钟` 本硕博开题、中期考核、毕业论文答辩、成果替代答辩、项目/奖学金评审、国内外学术会议 Oral 及正式组会，尤其适合需要 **100% PowerPoint 原生可编辑形状/公式**、严格数据保真及配套脱稿逐字稿与备询附录页（Backup Slides）的场景。
- **不适用边界与替代方案**：
  1. **50+ 页全屏密集多行数学定理证明**：PowerPoint 的 OMML 公式适合展示单页核心模型方程，整页多行矩阵推导建议直接使用 LaTeX **`Beamer`** 或 **`Typst (touying)`**。
  2. **需要现场跑代码或浏览器交互拖拽（D3 / WebGL）**：静态 `.pptx` 容器不支持实时前端交互，建议使用 **`Slidev`**、**`Quarto (Reveal.js)`** 或 **`Marp`**。
  3. **发布会级复杂补间动画（Morph / 三维镜头推拉）**：本流水线聚焦静态单页信息层级与论证严密度，复杂时间轴动画需在导出原生 `.pptx` 后用桌面端 PowerPoint / Keynote 手动添加。
  4. **无真实数据的前期空想**：严守零幻觉原则，无真实实验/实证数据时仅绘制研究设计与预期假说框图，绝不编造实验指标或显著性结果。
  5. **跨平台真机渲染差异**：`visual-qa` 在 Windows（已装 Microsoft PowerPoint）下调用原生 COM 接口做 100% 像素级实拍；在 macOS / Linux 下自动切换为 `LibreOffice --headless` 转 PDF + `PyMuPDF` 光栅化巡检，个别中文字体行距可能存在 `1–2 px` 渲染偏差。

---

## 投喂资料清单（Input Checklist）

调用时在工作区准备以下资料效果最佳（所有原始文件均只读不改）：

1. **核心真值主文档（必需）**：已定稿的论文、学位论文或答辩报告书（`.docx` / `.pdf` / `.tex` / `.md`），作为全部样本量、实验指标、回归系数与术语口径的唯一基准。
2. **答辩赛制与时长规则（必需）**：明确陈述上限与提问时长（如“10分钟陈述 + 5分钟提问”或“12分钟会议 Oral”），以及评审打分侧重点。
3. **个人贡献与事实红线（合作课题必需）**：一句话交代团队分工边界（例如：“历史问卷/实验平台由课题组前期采集搭建，数据清洗、核心建模代码与初稿撰写由我独立完成”）。
4. **一手过程与视觉证据包（强烈推荐）**：论文矢量原图、采样地图、核心实验/实证代码脚本（`.py` / `.R` / `.do`）、外审 `Response Letter`、录用或获奖证明。
5. **院校/会议官方母版（可选）**：学校 `.pptx` 模板或高清透明校徽 PNG。

---

## 答辩时长 × 逐字稿字数 × PPT 页数参考标准

国际科技传播指南（*PLOS Computational Biology* Bourne 2007; Naegle 2021）建议英文学术报告净语速控制在 **`120–140 wpm`**，单页停留约 **`40–60 秒`**。中文严肃学术答辩扣除翻页（`1.5–2 秒/页`）、激光笔指图、公式重音减速与眼神停顿后，吐字清晰的**有效净落稿语速为 `180–210 汉字/分钟`**，并需预留 **`8%–10%` 机动安全缓冲**防止超时被答辩主席打断：

| 规定陈述上限 | 目标完播时长<br>*(预留 8–10% 缓冲)* | 中文逐字稿净字数<br>*(`185–205 字/分`)* | 英文逐字稿词数<br>*(`125–135 wpm`)* | 建议正片页数<br>*(含封面与致谢)* | 附录备询页<br>*(问答跳转用，不计时)* | 典型场景 |
| :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **5 分钟** | `4分30秒` | **830 – 950 字** | `560 – 620 words` | **6 – 8 页** | `1 – 2 页` | 会议快闪（Lightning Talk）、简短中期检查 |
| **8 分钟** | `7分15秒` | **1,350 – 1,500 字** | `900 – 980 words` | **9 – 12 页** | `2 页` | 常规本科毕业答辩、课程专题汇报 |
| **10 分钟** | `9分00秒 – 9分15秒` | **1,700 – 1,950 字** | `1,120 – 1,250 words` | **12 – 15 页** | `2 – 3 页` | 本科优毕/成果替代答辩、奖学金答辩 |
| **12 分钟** | `11分00秒` | **2,050 – 2,300 字** | `1,380 – 1,500 words` | **13 – 16 页** | `2 – 3 页` | 国内外学术会议分论坛 Oral（`12+3 min`） |
| **15 分钟** | `13分45秒` | **2,550 – 2,850 字** | `1,720 – 1,880 words` | **17 – 22 页** | `3 – 4 页` | 硕士开题/学位答辩、省部/国家级项目评审 |
| **20 分钟** | `18分15秒` | **3,400 – 3,800 字** | `2,280 – 2,500 words` | **22 – 28 页** | `3 – 5 页` | 硕士学位答辩（长场）、青年学者论坛报告 |
| **30 分钟** | `27分30秒` | **5,100 – 5,700 字** | `3,450 – 3,750 words` | **30 – 40 页** | `5 – 8 页` | 博士学位论文答辩、人才计划答辩 |
| **45 分钟** | `41分00秒` | **7,600 – 8,500 字** | `5,100 – 5,600 words` | **40 – 52 页** | `6 – 10 页` | 博士长场答辩、教职应聘报告（Job Market Talk） |

完整认知负荷文献依据、章节时长配比（背景 `10–15%` / 核心方法与个人贡献 `55–65%` / 结果与价值 `15–20%` / 局限与致谢 `5–10%`）及主流开源 PPT Skill 对比见 [`references/authoritative-pacing-and-benchmarks.md`](references/authoritative-pacing-and-benchmarks.md)。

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

### 方式二：在 AI 编程助手中一句话调用

```text
请调用 paper-to-defense-ppt 准备一套【10分钟毕业答辩 / 15分钟硕士开题 / 12分钟会议Oral】的原生可编辑 PPT 与配套打印版逐字演讲稿：
- 真值主文档：./paper_final.docx（严禁修改原文件）
- 过程图表与代码素材：./figures/ 与 ./main_analysis.py
- 团队分工边界：【例如：基础数据集由课题组前期整理，核心模型构建、消融实验与论文执笔由我独立完成】
请按规程先出秒级配速大纲，我确认后再试制 1 页最高难度样板页 + 单页逐字稿校准字号。
```

### 方式三：命令行独立调用流水线

脚本内含 PEP 723 依赖头，安装 [`uv`](https://docs.astral.sh/uv/) 后可直接零配置运行（首次执行会自动检测并按需克隆 `hugohe3/ppt-master` 至缓存目录）：

```bash
# 1. 自动检查或并行拉取底层开源引擎（ppt-master / html-to-pptx / frontend-slides）
uv run scripts/defense_deck_toolkit.py ensure-engines --engines ppt-master --output validation/engines.json

# 2. 合并 PDF 防串台拆图与代码标识符扫描
uv run scripts/defense_deck_toolkit.py extract-pdf-manifest \
  --pdf supplement.pdf --pages "1-4" --dpi 250 \
  --out-dir images/extracted --output validation/pdf_manifest.json

# 3. 初始化 16:9 幻灯片项目
uv run scripts/defense_deck_toolkit.py init-project \
  --name my_defense --dir ./workspace --format ppt169 --output validation/init.json

# 4. 并行执行几何与字号门禁 + 编译原生可编辑 PPTX（带备注）+ 并行实拍质检与打印版 Word 讲稿导出
uv run scripts/defense_deck_toolkit.py compile-deck \
  --project-dir ./workspace/my_defense_ppt169_* \
  --output ./final_defense.pptx \
  --visual-qa \
  --script-md ./speech_script.md \
  --script-docx ./speech_script.docx \
  --report validation/compile_report.json

# 5. 四端术语与样本量一致性核对
uv run scripts/defense_deck_toolkit.py audit-consistency \
  --ground-truth ./paper_final.docx \
  --pptx ./final_defense.pptx \
  --script-docx ./speech_script.docx \
  --output validation/consistency_audit.json
```

---

## 目录结构

```text
paper-to-defense-ppt/
├── SKILL.md                                           # Agent 六阶段硬门禁执行规程与并行编排说明
├── scripts/
│   └── defense_deck_toolkit.py                        # 八合一 CLI（开源引擎自动拉起、并行门禁编译、跨平台实拍质检、四端核对）
├── references/
│   ├── authoritative-pacing-and-benchmarks.md         # 5–45 分钟中英双语语速字数页数标准、文献依据与开源生态对比
│   ├── projection-typography-and-palettes.md          # 1280×720 SVG→PPT 投影字号换算规范与三套通用学科色板
│   └── speech-and-qa-playbook-spec.md                 # 图稿分离双轨逐字稿规范与四步法评委追问应答模板
└── tests/
    └── test_toolkit_suite.py                          # 引擎发现、投影字号拦截、双语讲稿导出与四端一致性单元测试套件
```

---

## 致谢与开源参考

- **底层幻灯片编译与版式开源引擎**：[`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)（SVG 转原生 DrawingML 与 OMML 公式）、[`Hasasasa/claude-skill-html-to-pptx`](https://github.com/Hasasasa/claude-skill-html-to-pptx)（HTML5 转可编辑 PPTX 与双栏比对）、[`zarazhangrui/frontend-slides`](https://github.com/zarazhangrui/frontend-slides)（非模板化演示视觉预设）
- **Agent PPTX 技能生态参考**：[`anthropics/skills`](https://github.com/anthropics/skills) (`skills/pptx`)、[`Gabberflast/academic-pptx-skill`](https://github.com/Gabberflast/academic-pptx-skill)、[`M1n-n9/academic-ppt-master`](https://github.com/M1n-n9/academic-ppt-master)
- **科学传播与认知负荷规范参考**：Michael Alley (*The Craft of Scientific Presentations*, Penn State Assertion-Evidence Framework)、Kristen M. Naegle (*PLOS Computational Biology*, 2021, `10.1371/journal.pcbi.1009554`)、Philip E. Bourne (*PLOS Computational Biology*, 2007, `10.1371/journal.pcbi.0030077`) 及 IEEE / ACS 会议投影可读性指南

## License

[MIT License](LICENSE)
