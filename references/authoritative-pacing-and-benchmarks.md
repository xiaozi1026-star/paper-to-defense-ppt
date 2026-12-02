# Authoritative Pacing, Word-Count, Slide-Count & Open-Source Benchmarks

This reference consolidates peer-reviewed scientific communication guidelines, university defense norms, and open-source agent skill benchmarks to calibrate **presentation duration, script word/character counts, slide budgets, and disciplinary framing**.

---

## 1. Authoritative Scientific Communication Foundations

1. **Assertion-Evidence Slide Architecture**
   - *Source*: Michael Alley (*Penn State University*), *The Craft of Scientific Presentations* (Springer, 2nd ed.).
   - *Core Principle*: Replace generic topic labels (`"Methodology"`, `"Results"`) with concise full-sentence assertions (`≤ 2 lines`) supported by visual evidence (diagrams, charts, schematics) instead of bulleted text walls. Empirical eye-tracking and recall studies show significantly lower cognitive load and higher comprehension.
2. ***PLOS Computational Biology* “Ten Simple Rules” Series**
   - Kristen M. Naegle (2021), *"Ten Simple Rules for Effective Presentation Slides"*, *PLOS Computational Biology*, `17(12): e1009554` (`doi:10.1371/journal.pcbi.1009554`):
     - **Rule 1**: Include only one primary takeaway per slide.
     - **Rule 3**: Use the slide heading to state the main finding (Action Title).
     - **Rule 7**: Design explicitly to avoid cognitive overload—eliminate micro-fonts and decorative clutter; budget roughly **`~1 minute (40–60 seconds) per slide`**.
   - Philip E. Bourne (2007), *"Ten Simple Rules for Making Good Oral Presentations"*, *PLOS Computational Biology*, `3(4): e77` (`doi:10.1371/journal.pcbi.0030077`).
3. **IEEE & ACS (American Chemical Society) Lecture-Hall Legibility Guidelines**
   - Conference projection rooms require significantly larger type than printed documents:
     - Slide Titles: **`24–36 pt`** (bold sans-serif)
     - Module / Card Headers: **`18–24 pt`**
     - Dense Evidence Card / Data Labels: **`13.5–16 pt` hard floor**
     - Micro-elements (axis ticks, DOI/provenance footers): **`10.5–12 pt` absolute floor**
   - *3-Meter (10-Foot) Step-Back Test*: Every relevant label on a `16:9` laptop screen must remain effortlessly legible from `3 meters` away.
4. **3-Second Visual Scan & Separation of Channels**
   - Nancy Duarte (*Slide:ology*) & Jean-luc Doumont (*Trees, Maps, and Theorems*): A slide must communicate its structural hierarchy within **3 seconds**; the speaker's voice delivers causal nuance, transitions, and caveats—never read verbatim off the screen.

---

## 2. Speaking Rate Calibration (Why Conversational Speed Fails in Defenses)

| Language | Everyday Conversation / Broadcast | **Recommended Net Academic Defense Rate** | Rationale for Net Rate Adjustment |
| :--- | :---: | :---: | :--- |
| **Chinese (Mandarin)** | `220–250` chars/min (conversation)<br>`260–300` chars/min (news broadcast) | **`180 – 210` Chinese chars/min**<br>*(Default target: `195 cpm`)* | Accounts for `1.5–2.0 s` slide transitions, laser-pointer visual orientación, equation/acronym articulation, and deliberate emphasis pauses. |
| **English** | `150–170` words/min (conversation) | **`120 – 140` words/min (wpm)**<br>*(Default target: `130 wpm`)* | Prevents rushed delivery over unfamiliar experimental plots and accommodates non-native listeners in international venues. |

> **Mandatory `8%–10%` Time Buffer**: Always target finishing `30–90 seconds` *before* the hard bell cutoff. Being cut off mid-conclusion by the session chair severely penalizes defense scores.

---

## 3. Master Duration × Verbatim Script × Slide Budget Matrix (`5 – 45 min`)

| Hard Slot Limit | Target Net Finish<br>*(with 8–10% buffer)* | Chinese Script Budget<br>*(`185–205 chars/min`)* | English Script Budget<br>*(`125–135 wpm`)* | Recommended Main Slides<br>*(incl. Cover & Ack)* | Untimed Backup Slides<br>*(Appendix for Q&A)* | Typical Academic Venue |
| :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **5 min** | `4m 30s` | **830 – 950 字** | `560 – 620 words` | **6 – 8** | `1 – 2` | Conference Lightning Talk, Poster Pitch, Brief Check-in |
| **8 min** | `7m 15s` | **1,350 – 1,500 字** | `900 – 980 words` | **9 – 12** | `2` | Undergraduate Thesis Defense, Course Capstone |
| **10 min** | `9m 00s – 9m 15s` | **1,700 – 1,950 字** | `1,120 – 1,250 words` | **12 – 15** | `2 – 3` | Honors / Thesis-Substitution Defense, Fellowship Interview |
| **12 min** | `11m 00s` | **2,050 – 2,300 字** | `1,380 – 1,500 words` | **13 – 16** | `2 – 3` | Standard Conference Oral Session (`12 min talk + 3 min Q&A`) |
| **15 min** | `13m 45s` | **2,550 – 2,850 字** | `1,720 – 1,880 words` | **17 – 22** | `3 – 4` | Master's Proposal / Thesis Defense, Grant Panel Review |
| **20 min** | `18m 15s` | **3,400 – 3,800 字** | `2,280 – 2,500 words` | **22 – 28** | `3 – 5` | Extended Master's Defense, Invited Young-Scholar Talk |
| **30 min** | `27m 30s` | **5,100 – 5,700 字** | `3,450 – 3,750 words` | **30 – 40** | `5 – 8` | Doctoral (PhD) Dissertation Defense, National Talent Defense |
| **45 min** | `41m 00s` | **7,600 – 8,500 字** | `5,100 – 5,600 words` | **40 – 52** | `6 – 10` | Full PhD Defense, Faculty Job-Market Seminar |

---

## 4. Section Time-Allocation & Disciplinary Framing Matrix

### 4.1 Recommended Time Budget by Section
- **Opening, Context & Research Gap**: **`10% – 15%`** (State the concrete bottleneck swiftly; never spend 30% of a defense lecturing committee experts on textbook background.)
- **Theoretical Framework, Methodology / Architecture & Personal Contribution**: **`55% – 65%`** (Core evaluation zone: identification strategy, model architecture, data curation rigor, and clear boundary of first-author work.)
- **Empirical / Experimental Results, Robustness & Practical Impact**: **`15% – 20%`** (Highlight primary effect sizes/gains first; keep secondary robustness tables in Backup Slides.)
- **Honest Limitations, Future Extensions & Acknowledgements**: **`5% – 10%`** (Pre-emptively acknowledge structural limitations—e.g., cross-sectional data, compute constraints, external validity—to disarm hostile Q&A.)

### 4.2 Disciplinary Evaluation Context Alignment
Never apply prestige labels from one academic culture blindly to another:
- **Computer Science / AI / ML**: Archival conference proceedings (`NeurIPS`, `ICML`, `CVPR`, `ACL`, `KDD`, etc.) are primary top-tier publications; terms like `"CCF-A"`, `"Top-Tier Conference (顶会)"`, and `"Oral / Spotlight"` are standard and accurate.
- **Economics / Management / Humanities / Life Sciences / Agriculture / Chemistry**: Peer-reviewed journals (`JCR Q1`, `SSCI/SCIE`, field top journals) are primary archival outputs, while conferences serve as working-paper feedback and scholarly exchange venues. Refer to major conferences accurately as `"premier international annual conferences / conference oral presentations (高水平国际学术年会 / 分论坛报告)"` rather than CS-style `"顶会"`.

---

## 5. Complementary Open-Source PPT Agent Skills

| Repository | Technical Approach | Best Paired Role |
| :--- | :--- | :--- |
| **`hugohe3/ppt-master`** | Compiles canonical `1280×720` SVGs into 100% native DrawingML shapes, connectors, OMML math, and Speaker Notes | **Primary compilation backend** for complex mechanism diagrams, equations, and native editable layouts |
| **`anthropics/skills` (`skills/pptx`)** | Official OOXML unpacking + `pptxgenjs` programmatic slide generation | **General-purpose backend** when `ppt-master` is unavailable |
| **`Gabberflast/academic-pptx-skill`** | Prompt-level rules for action titles, exhibit discipline, and clean academic slides | **Conceptual peer**; `paper-to-defense-ppt` extends this with 1-slide prototyping, dual-track `.docx` scripts, and deterministic Python QA gates |
| **`M1n-n9/academic-ppt-master`** | Maps single papers into a 5-section reading seminar deck | **Lightweight alternative** for informal weekly journal clubs |
