# Single-Source-of-Truth (SSOT) Verbatim Script & Committee Q&A Specification

This specification governs the **Single-Source-of-Truth (`speech_script.md`)** authoring workflow: you write **one** structured Markdown script, and `defense_deck_toolkit.py` (`compile-deck` or `sync-script`) automatically derives **clean PowerPoint Speaker Notes** (stripping stage cues and Q&A) *and* compiles a **lectern-ready printable Word (`.docx`) manual**—eliminating dual-file maintenance and drift.

---

## 1. Slide-Script Decoupling ("See in 3 Seconds, Hear in 45 Seconds")

- **Slide Visual Layer**: Full-sentence Action Title + extracted paper figures / causal or system architecture diagrams + concise metric callouts. Zero multi-sentence prose blocks.
- **Auto-Derived Track A — Embedded PPTX Speaker Notes**: `parse_ssot_speech_script()` automatically strips `[stage cues]` / `【舞台动作提示】`, Markdown bold markers, and Part II Q&A, writing clean teleprompter text into `notes/total.md` and `.pptx` `notes_slide`.
- **Auto-Derived Track B — Printable Lectern `.docx`**: `export-script-docx` renders `12 pt` spoken paragraphs, highlights `[stage/pointer cues]` in `10.5 pt` muted amber italics so they are never read aloud by mistake, and formats the Q&A defense playbook at the end.

---

## 2. Standard SSOT Markdown Structure (`speech_script.md`)

Use `### P01 | ...` (or `### Slide 01 | ...`, optionally with `<!-- slide: 01_cover -->` when custom SVG filenames are used) for each slide, followed by `## Part II: High-Probability Committee Q&A Playbook`:

```markdown
# <Presentation Title> — Verbatim Speech Script & Q&A Playbook

- **Presenter**: <Name / Affiliation> | **Slot**: 12 min Talk + 3 min Q&A (Target Finish: 11m 00s)
- **Budget**: ~2,150 Chinese chars (or ~1,430 English words)

---

## Part I: Slide-by-Slide Verbatim Script (P01 – P16)

### P01 | Cover Slide (00:00 – 00:25 | 25s) <!-- slide: 01_cover -->
> **【Stand steady, scan the committee, speak at a measured pace】**
> Good morning, members of the committee. Today I present our work on ...

---

### P02 | Bottleneck & Motivation (00:25 – 01:15 | 50s) <!-- slide: 02_motivation -->
> [Point to the latency-accuracy tradeoff curve extracted from Figure 1]
> While dense attention models reach **mAP = 84.6%** on standard benchmarks, tail latency spikes above **140 ms** under edge memory constraints. This motivates our core design question on Slide 3.

---

## Part II: High-Probability Committee Q&A Playbook (Linked to Backup Slides)

### Q1 (CS / Systems Example): Baseline Fairness & Compute Overhead
- **【Committee Subtext】**: Testing whether accuracy gains come from extra FLOPs or hyperparameter tuning rather than the proposed module.
- **【Direct Opening Answer】**: All baselines were re-trained under identical FLOP budgets and cosine schedules—please see **Backup Slide P15**.
- **【Quantitative Anchor】**: At matched **4.2 GFLOPs**, our sparse routing block improves **F1 = 79.4%** (+3.8 points over the strongest baseline) while cutting peak VRAM by **28%**.
- **【Honest Boundary & Next Step】**: On ultra-short sequences (< 64 tokens), kernel launch overhead offsets routing savings; fusing the CUDA dispatch kernel is our immediate next step.

### Q2 (Biomedical / Empirical Science Example): Unobserved Confounding & External Validity
- **【Committee Subtext】**: Challenging whether observational associations hold outside the primary cohort or under unmeasured confounding.
- **【Direct Opening Answer】**: We bounded potential confounding through both propensity-score overlap weighting and external multi-center validation on **Backup Slide P16**.
- **【Quantitative Anchor】**: Across the validation cohort (**n = 2,480**), the adjusted hazard ratio remains consistent (**HR = 0.74**, 95% CI: 0.63–0.87, *p* < 0.001), with an E-value of **2.04**.
- **【Honest Boundary & Next Step】**: Median follow-up is currently 24 months; longer-horizon prospective tracking is underway to assess 5-year durability.
```

---

## 3. Four Rules for Spoken Clarity & Q&A Control

1. **Write for the Ear, Not the Eye**: Convert nested written clauses into direct subject-verb statements. State **direction, substantive magnitude, and domain intuition** (e.g., *"cuts P99 latency by 34 percent"* or *"lowers hazard risk by 26 percent"*), rather than reading raw parenthetical decimals aloud.
2. **Bridge Every Slide with a Forward Hook**: Make the final sentence of Slide `k` raise the exact question answered by Slide `k+1`.
3. **Candid Collaboration Boundaries**: State clearly what infrastructure, prior datasets, or clinical/field collection came from broader team efforts versus what architecture, code, experiments, and writing were executed independently by the presenter.
4. **4-Step Q&A Formula**: **Reviewer Subtext → 1-Sentence Headline Conclusion → Backup Slide Jump + Hard Metric → Candid Scope Boundary & Ongoing Extension**.
