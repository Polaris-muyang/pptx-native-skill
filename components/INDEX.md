# PPTX Design Component Library — Index

All components below produce **100% PowerPoint-native, independently editable** 16:9 (`13.333" × 7.5"`) slides verified with `scripts/office/validate.py` and Microsoft PowerPoint 16.0 rendering.

> **Exact function parameters & defaults**: See [SIGNATURES.md](SIGNATURES.md) — do **not** read full `.py` source files unless debugging a traceback.

---

## 1. Layout Components Registry

- **S-tier (default · pure OOXML)**: Cross-platform workhorses supplying 70%–80% of a deck.
- **A-tier (signature · pick 1–2/deck)**: Cutouts, high-contrast photography, Morph pairs, or Windows PowerPoint COM booleans.
- **B-tier (manual/experimental only)**: Never auto-selected; use only on explicit request.

| Component ID | Tier | Function (`from components import ...`) | Best-Fit Scenarios | Preview |
|---|---|---|---|---|
| `bento_kpi_grid` | S | `render_bento_kpi_grid()` | KPI dashboards, executive metric summaries, highlight grids | [Preview](previews/bento_kpi_grid.jpg) |
| `executive_chart_insight` | S | `render_executive_chart_insight()` | Native `<c:chart>` (column/bar/line) + right-side insight cards | [Preview](previews/executive_chart_insight.jpg) |
| `before_after_chart_takeaway` | S | `render_before_after_chart_takeaway()` | Before/After 2-bar `<c:chart>` + click-revealed single takeaway | [Preview](previews/before_after_chart_takeaway.jpg) · [Seq](previews/before_after_chart_takeaway_sequence.jpg) |
| `milestone_timeline` | S | `render_milestone_timeline()` | Roadmaps & timelines (`track_style="wave"\|"ascending"\|"flat"`) | [Preview](previews/milestone_timeline.jpg) |
| `native_business_table` | S | `render_native_table_slide()` | Parameter tables, pricing matrices, KPI tables w/ row/col highlight | [Preview](previews/native_business_table.jpg) |
| `comparison_columns` | S | `render_comparison_columns_slide()` | 2–3 option comparisons with recommended badge & accent border | [Preview](previews/comparison_columns.jpg) |
| `closing_summary` | S | `render_closing_summary_slide()` | 1–3 numbered takeaways + CTA (`summary_cta`) or minimal Q&A | [Preview](previews/closing_summary.jpg) |
| `step_reveal_flow` | S | `render_step_reveal_flow()` | 2–5 step click-revealed processes / SOPs / pipelines | [Preview](previews/step_reveal_flow.jpg) |
| `frosted_step_curtain_divider` | S | `render_frosted_step_curtain_divider()` | Airy photo-anchored chapter divider with staggered frosted curtains | [Preview](previews/frosted_step_curtain_divider.jpg) |
| `static_image_compositions` | S / A | `render_editorial_mask_slide()` (S), `render_gradient_field_slide()` (S), `render_layered_cutout_slide()` (A) | Asymmetric masked photo, macro scrim+color field, or layered cutout | [Preview](previews/static_image_compositions.jpg) |
| `auto_choreographer` | S | `auto_choreograph_slide()` | Automatic restrained entrances & transitions (≤7 elements/slide) | [Sample](animation_samples/06_auto_choreographed_business.pptx) |
| `studio_product_hero` | A | `render_studio_product_hero()`, `render_baseline_product_cover()` | Dark-studio hardware hero cover with dual rim lights & cutout | [Preview](previews/studio_product_hero.jpg) |
| `glassmorphism_showcase` | A | `render_glassmorphism_showcase_slide()` | Frosted glass cards (`split_hero` / `dual_cards`) over luminous scenes | [Preview](previews/glassmorphism_showcase.jpg) |
| `geometric_collage` | A | `render_geometric_collage_slide()` | Replaceable polygon mosaics (`pattern="triangle_x"\|"hex_cluster"`) | [Tri-X](previews/geometric_collage_triangle_x.jpg) · [Hex](previews/geometric_collage_hex_cluster.jpg) |
| `magazine_interleave` | A | `render_magazine_interleave_slide()` | Swiss 12×6 grid poster sandwiching cutout between solid/hollow text | [Preview](previews/magazine_interleave.jpg) |
| `gradient_mask_text_knockout` | A | `render_gradient_mask_text_knockout()` + `apply_boolean_ops()` | Photographic cover w/ PowerPoint COM subtracted text knockout | [Light](previews/gradient_mask_knockout_light.jpg) · [Dark](previews/gradient_mask_knockout_dark.jpg) |
| `giant_number_split_divider` | A | `render_giant_number_split_divider()` + `apply_boolean_ops()` | Giant overflowing chapter digit split via PowerPoint COM | [Preview](previews/giant_number_split_divider.jpg) |
| `diagonal_cutout_text_divider` | A | `render_diagonal_cutout_text_divider()` + `apply_boolean_ops()` | Diagonal split photo/white divider with COM cutout text | [Preview](previews/diagonal_cutout_text_divider.jpg) |
| `nested_diamond_window_divider` | A | `render_nested_diamond_window_divider()` | Pure-OOXML concentric diamond windows using `useBgFill="1"` | [Preview](previews/nested_diamond_window_divider.jpg) |
| `crescent_photo_cascade` | A | `render_crescent_photo_cascade()` | 4–6 photo crescent arc showcase with reflections | [Preview](previews/crescent_photo_cascade.jpg) |
| `tilted_mosaic_wall` | A | `render_tilted_mosaic_wall()` | 8–16 photo rotated stepped grid with breathing pocket | [Preview](previews/tilted_mosaic_wall.jpg) |
| `radial_donut_gallery` | A | `render_radial_donut_gallery()` | 3–6 annular photo sectors + editorial left panel | [Preview](previews/radial_donut_gallery.jpg) |
| `interactive_toc_and_nav` | A | `render_interactive_toc_slide()`, `add_interactive_nav_bar()` | Click-to-jump agenda & Morph-tracked nav pill (zero VBA) | [Preview](previews/interactive_toc_and_nav.jpg) |
| `image_morph_zoom_pair` | A | `render_image_morph_zoom_pair()` | Overview-to-ROI Morph zoom (`detail_image_side="left"\|"right"`) | [Preview](previews/image_morph_zoom_pair.jpg) · [Seq](previews/image_morph_zoom_pair_sequence.jpg) |
| `morph_card_expand_pair` | A | `render_morph_card_expand_pair()` | 3-card overview expanding via Morph into full detail slide | [Preview](previews/morph_card_expand.jpg) |
| `morph_parallax_pair` | A | `render_morph_parallax_pair()` | 3-plane depth parallax Morph across adjacent slides | [Preview](previews/morph_parallax_pair.jpg) |
| `morph_story_sequence` | A | `render_morph_story_sequence()` | 3-slide Morph orb/wave & Bezier motion-path story | [Preview](previews/morph_story_sequence.jpg) |
| `perspective_3d_wall` | B | `render_perspective_3d_wall()` | 3D `<a:scene3d>` photo wall (desktop PowerPoint only) | [Preview](previews/perspective_3d_wall.jpg) |
| `quiz_answer_reveal` | B | `render_quiz_answer_reveal_slide()` | Classroom Q&A click-triggered answer reveal | [Preview](previews/quiz_answer_reveal.jpg) |
| `hanzi_stroke_order` | B | `render_hanzi_stroke_order_slide()` | **Deprecated** — excluded from formal deliverables | [Preview](previews/hanzi_stroke_order.jpg) |

**Related**: [SIGNATURES.md](SIGNATURES.md) · [DESIGN_PRINCIPLES.md](DESIGN_PRINCIPLES.md) · [qa_check.py](qa_check.py) · [animation_samples/INDEX.md](animation_samples/INDEX.md)

---

## 2. Quick Setup & Special Patterns

```python
import sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches

SKILL_DIR = Path("<SKILL_DIR>").resolve()
sys.path[:0] = [str(SKILL_DIR), str(SKILL_DIR / "scripts")]

from components import DeckTheme, EXECUTIVE_SLATE_LIGHT, apply_deck_theme_to_presentation

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
blank = prs.slide_layouts[6]
# Prefer a custom DeckTheme per domain/client; presets: KEYNOTE_OBSIDIAN, EXECUTIVE_SLATE_LIGHT, CULTURAL_XUAN_WARM, ACADEMIC_MINIMAL
apply_deck_theme_to_presentation(prs, EXECUTIVE_SLATE_LIGHT)
```

- **Windows PowerPoint COM Boolean Ops** (`render_gradient_mask_text_knockout`, `render_giant_number_split_divider`, `render_diagonal_cutout_text_divider`): collect returned op dicts, `prs.save("deck.pptx")`, then call `apply_boolean_ops("deck.pptx", com_ops)`.
- **Atomic Helpers**: `set_shape_reflection()` & `set_scene3d_perspective()` (`effects_3d.py`); `set_slide_background_picture()`, `set_shape_use_bg_fill()`, `set_text_picture_fill()` (`section_dividers.py`). Exact signatures in [SIGNATURES.md](SIGNATURES.md).
- **Compatibility**: Pure-OOXML components run cross-platform; COM boolean ops and `perspective_3d_wall` require desktop PowerPoint (Windows for COM). Override `title_font`/`body_font` per brand; LibreOffice may flatten group 3D.
