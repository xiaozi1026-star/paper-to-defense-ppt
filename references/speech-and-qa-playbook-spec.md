# Dual-Track Verbatim Speech Script & Committee Q&A Playbook Specification

This specification governs the synchronized authoring of **(1) embedded PowerPoint Speaker Notes** and **(2) a standalone lectern-ready Word (`.docx`) verbatim speech script + Q&A defense playbook**.

---

## 1. Slide-Script Decoupling Principle ("See in 3 Seconds, Hear in 45 Seconds")

- **Slide Visual Layer**: Holds only a full-sentence Action Title, causal/architectural diagrams, key quantitative anchors, and authentic visual exhibits. Zero multi-sentence paragraphs.
- **Track 1 — Embedded PowerPoint Speaker Notes (`notes/` → `.pptx` Notes Pane)**: Clean, continuous spoken text per slide (free of Markdown tables or formatting clutter) for Presenter View teleprompter use.
- **Track 2 — Printable Lectern Manual (`speech_script.md` → `speech_script.docx`)**: Complete rehearsal and podium document featuring per-slide time budgets, `[stage/gesture/pause cues]` rendered in muted amber italics, transition hooks, and a structured Q&A defense section.

---

## 2. Standard Markdown Template (Compatible with `export-script-docx`)

Format `speech_script.md` as follows so `defense_deck_toolkit.py export-script-docx` automatically styles headings, stage cues, spoken emphasis, and Q&A tables:

```markdown
# <Presentation Title> — Verbatim Speech Script & Q&A Playbook

- **Presenter**: <Name / Role> | **Slot**: 12 min Talk + 3 min Q&A (Target Finish: 11m 00s)
- **Target Net Budget**: ~2,150 Chinese chars (or ~1,430 English words)

---

## Part I: Main Presentation Script (P01 – P14)

### P01 | Cover Slide (00:00 – 00:25 | 25s)
> **【Stand steady, scan the committee, speak at a measured pace】**
> Good morning, members of the committee. Today I am presenting our research on ...

---

### P02 | Research Motivation & Core Bottleneck (00:25 – 01:15 | 50s)
> [Gesture toward the left-hand benchmark plot]
> Existing approaches achieve strong accuracy under clean benchmarks, yet degrade sharply under ...
> This raises our central research question on the next slide.

---

## Part II: High-Probability Committee Q&A Playbook (Linked to Backup Slides)

### Q1: Potential Endogeneity / Unobserved Confounders (or Baseline Fairness)
- **【Committee Subtext】**: Testing whether the claimed effect is merely selection bias or hyperparameter tuning.
- **【Direct Opening Answer】**: That is a central identification concern—we address it directly on **Backup Slide P15**.
- **【Quantitative Anchor】**: Specifically, across both instrumental-variable specifications (first-stage F = 42.8) and placebo falsification tests ...
- **【Honest Boundary & Future Work】**: Because our current dataset is cross-sectional, long-run dynamic adaptation remains an open question that our ongoing panel wave is designed to test.
```

---

## 3. Four Writing Rules for Natural Spoken Delivery

1. **Write for the Ear, Not the Eye**: Break dense written clauses into crisp subject-verb sentences. Speak **direction, magnitude, and substantive intuition** (e.g., *"reduces tail latency by 34 percent"* or *"raises adoption probability by 7.7 percentage points"*), rather than reading out four-decimal standard errors in parentheses.
2. **End Every Slide with a Forward Hook**: The final sentence of Slide `N` should motivate Slide `N+1` (e.g., *"Establishing average gains still leaves open *how* the mechanism operates—which brings us to our three-channel decomposition on Slide 11"*).
3. **Transparent Credit & Collaboration Boundaries**: Whenever field data, lab infrastructure, or co-author conference presentations involve broader team efforts, state the exact boundary candidly and pivot immediately to the presenter's independent contributions.
4. **4-Step Q&A Defense Formula**: Structure every anticipated committee question around:
   1. **Subtext** (what methodological flaw the reviewer suspects) →
   2. **Headline Conclusion** (calm, direct 1-sentence answer) →
   3. **Backup Slide Jump + Hard Metric** (*"Please see Backup Slide P15..."*) →
   4. **Methodological Humility** (acknowledge scope boundaries and concrete next steps).
