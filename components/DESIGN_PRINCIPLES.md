# PPT Design Principles & Theme-to-Component Selection Guide

Distilled from systematic analysis of 20 public presentation systems and 5 deep-dive case studies. Use these rules to **select, combine, and adapt** components dynamically by topic rather than repeating a single rigid template.

---

## 1. Visual Hierarchy & Layout Laws
- **One Core Message per Slide**: Titles state the *conclusion/insight* (e.g. "Q4 营收同比提升 42%"), never a generic label ("财务数据").
- **35%–50% Breathing Whitespace**: Avoid edge-to-edge card stuffing; keep outer margins ≥ `0.55"`–`0.70"` on 16:9 (`13.333" × 7.5"`).
- **70 / 20 / 10 Color Dominance**:
  - **70%** canvas / primary neutral ground (dark navy `#090E1A`, crisp off-white `#F8FAFC`, or warm rice-paper `#F6F1E7`).
  - **20%** secondary container / soft supporting tone.
  - **10%** high-contrast focal accent (gradient pill, key metric, or seal-red highlight).
- **Typographic Scale & CJK/Latin Pairing**:
  - Eyebrow: `10–11pt` uppercase/tracked accent.
  - Slide Headline: `26–32pt` bold (`Microsoft YaHei` for tech/business; `STXingkai` / `STZhongsong` for culture/editorial).
  - Hero Display Metric: `44–64pt` bold (`Segoe UI` / `Georgia`) with optional native `<a:gradFill>`.
  - Body / Insight: `11.5–13.5pt`, line-spacing `1.35–1.55`, ≤ 2–3 lines per card.
  - Always run `fontTools` rare-CJK glyph coverage checks for classical/cultural copy.
- **No-Photo / Explanatory Slide Anti-Template Rule**:
  - Never stack identical rounded-rectangle cards across 2+ consecutive text-only slides.
  - Replace card boxes with **open canvas + `0.5pt` hairline rules** (top rules or clean column dividers) and let **oversized typography** (`72–130pt` key metric/numeral, `hollow=True` or `6–10%` watermark display word, or asymmetric `3:7` split) act as the visual anchor.
  - Give bare solid canvases subtle air: pair with a low-contrast `--ref` interior texture backdrop, a `5–7%` `add_editorial_grid()`, or soft `10–16%` `add_environment_lighting()` instead of flat dead white/black.
  - Use fixed boxed components (`bento_kpi_grid`, `comparison_columns`, etc.) selectively for dense metrics/comparisons; compose conceptual or narrative text slides freely from primitives.

---

## 2. Theme-to-Component Selection Matrix

| Presentation Domain | Palette & Mode | Typography Pairing | Recommended Component Pipeline |
|---|---|---|---|
| **商务与企业汇报** (Business / Executive) | Light crisp (`#F8FAFC`) + Deep Cobalt (`#1E40AF`) & Cyan (`#0EA5E9`) | `Microsoft YaHei` + `Segoe UI` | Cover (`frosted_step_curtain_divider`) → Interactive TOC (`render_interactive_toc_slide`) → KPI Bento (`render_bento_kpi_grid`, light) → Native Chart (`render_executive_chart_insight`) → Roadmap (`render_milestone_timeline`) + Top Nav Bar + Morph |
| **科技与人工智能** (AI / Tech Keynote) | Dark midnight (`#090E1A`) + Electric Cyan (`#38BDF8`) → Violet (`#818CF8`) | `Microsoft YaHei` + `Segoe UI` Bold | Cover (`diagonal_cutout_text_divider` or dark editorial) → Interactive TOC (dark) → Dark Bento KPI (`render_bento_kpi_grid`, dark) → Native Benchmark Chart (`render_executive_chart_insight`, dark) → Architecture / Timeline (`render_milestone_timeline`, dark) + Morph |
| **中国传统文化与艺术** (Culture / Museum) | Warm paper (`#F6F1E7`) + Ink (`#22201E`) + Sage/Ochre (`#4D7240` / `#8C5638`) + Seal Red (`#B33A2E`) | `STXingkai` + `STZhongsong` + `Georgia` | Cover (`nested_diamond_window_divider` or `giant_number_split_divider`) → Gallery (`crescent_photo_cascade` / `radial_donut_gallery` / `perspective_3d_wall`) → Timeline (`render_milestone_timeline`, warm palette) → Closing (`frosted_step_curtain_divider`) |
| **教育与学术汇报** (Academic / Thesis) | Ultra-clean Light (`#FFFFFF`/`#F8FAFC`) + Slate (`#1E293B`) + Teal (`#0F766E`) | `STZhongsong` / `Microsoft YaHei` + `Georgia` | Section Divider (`frosted_step_curtain_divider`) → Methodology Timeline (`render_milestone_timeline`) → Experimental Data (`render_executive_chart_insight`) → Summary Bento (`render_bento_kpi_grid`, light) |
