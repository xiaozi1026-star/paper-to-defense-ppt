# 1280×720 SVG → PowerPoint Projection Typography, Grid & Academic Palettes

This reference defines the geometric, typographic, and color standards for `paper-to-defense-ppt` when compiling `16:9` widescreen slides (`viewBox="0 0 1280 720"` mapped to `13.333 × 7.5 in` / `960 × 540 pt` PowerPoint slides).

---

## 1. Projection Font-Size Conversion Table (`SVG px × 0.75 = PowerPoint pt`)

Because `1280 × 720` SVG pixels map to `960 × 540` PowerPoint points, **every SVG `font-size` is multiplied by `0.75` in the final `.pptx`**. Enforce the following floors to guarantee back-row legibility in lecture halls:

| Slide Hierarchy Role | SVG `font-size` (`px`) | Resulting PPT Size (`pt`) | Font Weight & Family | Density / Length Constraint |
| :--- | :---: | :---: | :--- | :--- |
| **Cover Hero Title** | `42 – 52 px` | **`31.5 – 39 pt`** | Bold (`700`), Sans-serif | Max 2 lines (`≤ 18` CJK chars or `≤ 10` EN words/line) |
| **Slide Action Title** | `33 – 36 px` | **`24.8 – 27 pt`** | Bold (`700`), Sans-serif | Single-line assertion (`≤ 26` CJK chars or `≤ 14` EN words) |
| **Section Kicker / Pill** | `16 – 18 px` | **`12 – 13.5 pt`** | Bold (`700`), Sans-serif | Module locator (e.g., `03 · Identification & Main Results`) |
| **Hero Metric / Core Equation** | `32 – 48 px` | **`24 – 36 pt`** | Bold `Arial` / Italic `Cambria Math` | Centerpiece effect sizes, `***` significance, primary equations |
| **Card / Module Header** | `24 – 26 px` | **`18 – 19.5 pt`** | Bold (`700`), Sans-serif | `≤ 12` CJK chars or `≤ 7` EN words per card header |
| **Card Body Phrases / Table Cells** | **`18 – 21 px`** | **`13.5 – 15.8 pt`** | Regular/Medium (`400/600`) | **Body median floor `18 px`!** Concise phrases only; sink prose to script |
| **Chart Axis Ticks / Minor Badges** | `16 – 18 px` | **`12 – 13.5 pt`** | Regular Sans-serif | Sample tags (`N = 1,240`), fixed-effect markers (`Yes`) |
| **Provenance Footer** | **`14 – 16 px`** | **`10.5 – 12 pt`** | Regular, `#64748B` | **Absolute deck-wide floor `14 px`!** Never emit `< 14 px` text |

---

## 2. Safe Canvas Grid & Width Estimation Formulas

1. **Widescreen Safe Zones (`1280 × 720`)**:
   - Horizontal safe margin: `x ∈ [48, 1232]` (`1184 px` active width)
   - Header zone (Kicker + Action Title + divider): `y ∈ [24, 122]`
   - Visual Evidence Canvas: `y ∈ [134, 658]` (`524 px` height; target `≥ 35%` whitespace)
   - Provenance & Page Number Footer: `y ∈ [670, 704]`
2. **Pre-Compilation Text Width Estimation (Prevents Box Overflow)**:
   - Each CJK character / full-width punctuation ≈ **`1.02 × font_size`**
   - Each lowercase ASCII letter / digit ≈ **`0.56 × font_size`**; uppercase ASCII ≈ **`0.68 × font_size`**
   - **Padding Rule**: Bounding container width must be `≥ estimated_text_width + 40 px` (`20 px` left/right padding) so native PowerPoint textboxes never wrap single orphan characters onto a new line.

---

## 3. Universal Anti-AI-Slop Academic Color Palettes

Avoid neon purple-pink gradients, pitch-black gaming backgrounds, or saturated rainbow cards. Choose a restrained editorial palette suited to the discipline (or extract colors directly from an official institutional `.pptx` template if provided):

### Palette A: Deep Academic Navy & Sky (CS / Engineering / AI / Medicine)
- **Canvas Background**: `#F8FAFC` (Card fill `#FFFFFF`, border `#E2E8F0`)
- **Primary Brand Navy**: `#0B2545` / `#0F172A`
- **Primary Accent Blue**: `#0284C7` (soft tint `#E0F2FE`)
- **Secondary Accent Amber / Teal**: `#D97706` (soft tint `#FEF3C7`) or `#0D9488` (`#CCFBF1`)
- **Body & Footer Neutrals**: Body `#334155`, Footer `#64748B`

### Palette B: Forest Pine & Harvest Gold (Agriculture / Ecology / Sustainability / Regional Dev)
- **Canvas Background**: `#FAF8F4` (Card fill `#FFFFFF`, border `#E4E0D6`)
- **Primary Forest Green**: `#1B4332`
- **Secondary Bamboo Green**: `#2D6A4F` (soft tint `#E8F3EE`)
- **Accent Harvest Amber**: `#B45309` / `#D97706` (soft tint `#FEF3C7`)
- **Body & Footer Neutrals**: Body `#1E293B`, Footer `#64748B`

### Palette C: Warm Ivory & Editorial Terracotta (Economics / Management / Humanities / Law)
- **Canvas Background**: `#F9F7F2` (Card fill `#FFFFFF`, border `#DEDAD0`)
- **Primary Charcoal Ink**: `#18181B`
- **Primary Accent Crimson/Terracotta**: `#991B1B` / `#B91C1C` (soft tint `#FEE2E2`)
- **Secondary Sage Green**: `#166534` (soft tint `#DCFCE7`)
- **Code / Equation Panel**: Dark slate `#0F172A` (`Consolas` `#E2E8F0`) or warm cream `#FFFBEB`

---

## 4. Cross-Platform Font Stack & Visual Asset Rules

1. **Zero-Garble Font Stacks**:
   - Chinese + English decks: `'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC', Arial, sans-serif`
   - English-only decks: `'Segoe UI', 'Helvetica Neue', Arial, sans-serif`
   - Equations & Code: `'Cambria Math', 'Times New Roman'` for mathematical variables; `'Consolas', 'JetBrains Mono', monospace` for code snippets.
2. **Text-Free AI Visuals**: Any AI-generated cover illustration or conceptual vignette must use strict `no text, no letters, no numbers, no watermarks` prompts and sit beneath native vector shapes/typography.
