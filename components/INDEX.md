# PPTX Design Component Library — Index

A growing, parameterized library of **100% PowerPoint-native, independently editable** slide design components distilled from real PPT design tutorials. Every component below has passed ISO/IEC 29500 schema & relationship validation (`scripts/office/validate.py`) and visual QA rendered in Microsoft PowerPoint 16.0 (`scripts/render_slides.py`).

> **How to expand this library**: Add new reusable components under `components/<category>.py`, export them in `components/__init__.py`, verify via `validate.py` + `render_slides.py`, and append a verified row to this index. Never mark an unverified component as verified. Incubate new techniques in B-tier and promote them to A or S after ISO XSD validation and visual inspection of a PowerPoint render.

---

## 1. Layout Components Registry

- **S-tier (general-purpose · automatic)** uses 100% pure OOXML for reliable cross-platform use and supplies 70%–80% of the deck’s default structure.
- **A-tier (signature techniques · as needed)** uses transparent cutouts, high-contrast photography, coordinated image sets, or Windows PowerPoint COM as the component requires. When needed, choose 1–2 per deck in the Step 0 visual brief.
- **B-tier (complex, limited, or experimental · development library)** is never selected automatically. Use only by explicit user request or for prototyping. Deprecated components are excluded from formal deliverables.

| Component ID | Tier | Function & Module | Best-Fit Scenarios | Key Native OOXML Techniques | Verification Status | Preview |
|---|---|---|---|---|---|---|
| `crescent_photo_cascade` | A | `render_crescent_photo_cascade()` (`components/multi_photo_layouts.py`) | 4–6 photo showcases, travel/culture/brand story pages, milestone progressions | Cubic Bezier `<a:custGeom>` crescent arc with 180° linear alpha-gradient, perspective-scaled overlapping `<a:blipFill>` cards, native `<a:reflection>` + `<a:outerShdw>` | **Verified** (`validate.py` PASS + PowerPoint 16.0 render) | [Crescent photo cascade](previews/crescent_photo_cascade.jpg) |
| `tilted_mosaic_wall` | A | `render_tilted_mosaic_wall()` (`components/multi_photo_layouts.py`) | 8–16 photo galleries, product/event recaps, portfolio covers, dynamic collage pages | Stepped 4×4 rotated grid (`rot_deg=-18°`) with upper-left breathing pocket, aspect-ratio-safe `<a:blipFill>` + `<a:srcRect>` center-crop, soft radial/linear backdrop | **Verified** (`validate.py` PASS + PowerPoint 16.0 render) | [Tilted mosaic wall](previews/tilted_mosaic_wall.jpg) |
| `perspective_3d_wall` | B | `render_perspective_3d_wall()` (`components/multi_photo_layouts.py`) | 12–20 photo hero walls and exhibition dividers. LibreOffice and web viewers may flatten the 3D perspective. Use only when explicitly requested for desktop PowerPoint. | Grouped `<p:grpSp>` with unified native 3D Perspective (`<a:scene3d>` `lon/lat/rev/fov`), 3-stop `0°` horizontal background gradient, left editorial anchor | **Verified** (`validate.py` PASS + PowerPoint 16.0 render) | [Perspective 3D wall](previews/perspective_3d_wall.jpg) |
| `radial_donut_gallery` | A | `render_radial_donut_gallery()` (`components/multi_photo_layouts.py`) | 3–6 featured visuals + structured narrative, case-study highlights, thematic intro slides | Exact multi-segment cubic Bezier annular sectors (`扇环`, `<a:custGeom>` + `<a:blipFill>`), right-bleed hub circle, mid-left alpha-faded editorial band + pill + tags | **Verified** (`validate.py` PASS + PowerPoint 16.0 render) | [Radial donut gallery](previews/radial_donut_gallery.jpg) |
| `giant_number_split_divider` | A | `render_giant_number_split_divider()` (`components/section_dividers.py`) | Chapter / section dividers (过渡页), numbered agenda breaks, bold editorial openers | Native PowerPoint COM `MergeShapes` Fragment (`拆分`) of left mask + giant overflowing digit, 20% transparent tinted mask hugging digit contour, 20% transparent white digit | **Verified** (`validate.py` PASS + PowerPoint 16.0 render) | [Giant number divider](previews/giant_number_split_divider.jpg) |
| `diagonal_cutout_text_divider` | A | `render_diagonal_cutout_text_divider()` (`components/section_dividers.py`) | Modern chapter dividers (过渡页), bold `PART N` / `CHAPTER` transitions, split photo/white covers | Native PowerPoint COM `MergeShapes` Combine (`组合` / XOR) of flipped right-triangle + hypotenuse-aligned rotated text, half-white / half-photo negative-space split | **Verified** (`validate.py` PASS + PowerPoint 16.0 render) | [Diagonal cutout divider](previews/diagonal_cutout_text_divider.jpg) |
| `nested_diamond_window_divider` | A | `render_nested_diamond_window_divider()` (`components/section_dividers.py`) | Elegant chapter dividers, luxury/culture/travel section breaks, depth-layered focal slides | Native `<p:bg>` background photo + 180° alpha-gradient scrim + 4 concentric 45° rounded diamonds using native Slide Background Fill (`<p:sp useBgFill="1">`) & 42pt ambient shadows (100% pure OOXML) | **Verified** (`validate.py` PASS + PowerPoint 16.0 render) | [Nested diamond divider](previews/nested_diamond_window_divider.jpg) |
| `frosted_step_curtain_divider` | S | `render_frosted_step_curtain_divider()` (`components/section_dividers.py`) | Minimalist editorial section dividers, airy photo-anchored covers, light-theme chapter openers | 4 staggered cubic Bezier bottom-right-rounded white curtains (`0%/25%/50%/75%` transparency) + native `<a:blipFill>` picture-filled editable chapter number (100% pure OOXML) | **Verified** (`validate.py` PASS + PowerPoint 16.0 render) | [Frosted step divider](previews/frosted_step_curtain_divider.jpg) |
| `interactive_toc_and_nav` | A | `render_interactive_toc_slide()` + `add_interactive_nav_bar()` (`components/interaction_nav.py`) | Interactive agendas, multi-chapter decks with persistent click-to-jump navigation & Morph pill tracking | Native `<a:hlinkClick action="ppaction://hlinksldjump"/>` + `RT.SLIDE` rels + `!!NavIndicator` Morph pill (zero macros/VBA, 100% pure OOXML) | **Verified** (PowerPoint 16.0 render + `qa_check.py`) | [Interactive TOC](previews/interactive_toc_and_nav.jpg) |
| `bento_kpi_grid` | S | `render_bento_kpi_grid()` (`components/data_viz_layouts.py`) | AI/Tech keynotes, executive metric summaries, product highlight grids (supports dark & light modes) | Asymmetric modular Bento cards + gradient border accent + native `<a:gradFill>` display metrics on `<a:rPr>` | **Verified** (PowerPoint 16.0 render v2 + `qa_check.py`) | [Bento KPI grid](previews/bento_kpi_grid.jpg) |
| `executive_chart_insight` | S | `render_executive_chart_insight()` (`components/data_viz_layouts.py`) | Quarterly business reviews, benchmark comparisons, financial/experimental data slides | 100% native editable PowerPoint `<c:chart>` (column/bar/line, de-cluttered axes, direct data labels) + 3 right-side executive insight cards | **Verified** (PowerPoint 16.0 render + `qa_check.py`) | [Executive chart](previews/executive_chart_insight.jpg) |
| `before_after_chart_takeaway` | S | `render_before_after_chart_takeaway()` (`components/data_viz_layouts.py`) | Before/After metric comparisons, single-takeaway executive slides with click-revealed insight (`DeckTheme`-aware) | Native editable 2-bar `<c:chart>` with zero baseline & explicit `<c:manualLayout>` visible from start; 1st click fades in single takeaway (`节省 X 分钟（Y%）`) + bar-to-bar connecting annotation from the same data input | **Verified** (`validate.py` + `12→9`/`12→10` sync + PowerPoint Slide Show `0/1→1/1`) | [Before and after chart](previews/before_after_chart_takeaway.jpg) · [Click reveal sequence](previews/before_after_chart_takeaway_sequence.jpg) |
| `milestone_timeline` | S | `render_milestone_timeline()` (`components/data_viz_layouts.py`) | Project roadmaps, historical timelines, product evolution (with optional sequential `<p:timing>` entrance; `track_style="wave"\|"ascending"\|"flat"`) | Full-bleed native cubic Bezier wave or ascending S-curve rail with soft translucent area wash, open hairline milestones, glowing focal node halo, `!!TimelineNode_i` Morph-ready naming | **Verified** (ISO XSD + strict QA + PowerPoint 16.0 render) | [Milestone timeline](previews/milestone_timeline.jpg) |
| `quiz_answer_reveal` | B | `render_quiz_answer_reveal_slide()` (`components/interactive_courseware.py`) | Purpose-built for classroom Q&A and interactive quizzes with click-to-reveal answers and explanations. | Native `<p:cTn nodeType="interactiveSeq">` (`evt="onClick"` + `<p:spTgt>`) binding 4 option cards + reveal button to pulse/zoom/float feedback & explanation | **Verified** (PowerPoint 16.0 COM `interactive_seqs=5` + render) | [Quiz answer reveal](previews/quiz_answer_reveal.jpg) |
| `hanzi_stroke_order` | B | `render_hanzi_stroke_order_slide()` (`components/interactive_courseware.py`) | Deprecated. Excluded from formal deliverables. | 实测放映限制：PowerPoint 原生直线擦除 `wipe_in` 无法还原折/钩曲线笔锋轨迹（观感偏平面覆盖），且纯触发器模式下点画布易误翻页 | **Deprecated / Experimental**（用户实测不采纳） | [Experimental stroke order](previews/hanzi_stroke_order.jpg) |
| `morph_story_sequence` | A | `render_morph_story_sequence()` (`components/interactive_courseware.py`) | Brand storytelling, keynote scene transitions, shape transformation sequences | 3-slide `!!StoryOrb` / `!!StoryWave` Morph (`ppEffectMorphByObject=3954`) + cubic Bezier `<p:animMotion>` flight path | **Verified** (PowerPoint 16.0 COM `transitions=[0,3954,3954]` + render) | [Morph story sequence](previews/morph_story_sequence.jpg) |
| `auto_choreographer` | S | `auto_choreograph_slide()` (`components/animation_choreographer.py`) | Zero-manual-setup business/courseware/storytelling decks; prevents animation clutter | Semantic shape-role detector (auto-skips backgrounds/nav/guides, caps ≤7 animated elements/slide, sets restrained entrances & transitions) | **Verified** (PowerPoint 16.0 COM `main_effects=13`) | [06_auto_choreographed_business.pptx](animation_samples/06_auto_choreographed_business.pptx) |
| `step_reveal_flow` | S | `render_step_reveal_flow()` (`components/process_and_zoom.py`) | Variable-step (2–5) progressive click-reveal processes, SOPs, inspection/engineering pipelines (`DeckTheme`-aware) | Title visible immediately; single shared `SlideTimeline` reveals each complete step group (number + native vector icon + title + desc + connector) per click, then advances cleanly | **Verified** (`validate.py` + `qa_check.py` + PowerPoint Slide Show `0/3→1/3→2/3→3/3→Slide 2`) | [Three-step inspection flow](previews/step_reveal_flow.jpg) |
| `image_morph_zoom_pair` | A | `render_image_morph_zoom_pair()` (`components/process_and_zoom.py`) | Overview-to-detail inspection, PCB/hardware defect highlights, product/UI zoom-ins (supports landscape & portrait, `detail_image_side="left"\|"right"`, exact `pointer_target`, custom `roi_color`, `DeckTheme`-aware) | Aspect-ratio-safe full image + thin ROI box (`!!ZoomROI`) → native PowerPoint Morph (`!!ZoomImage` `<a:srcRect>` crop interpolation; `"right"` keeps zero sideways shift in same picture stage) → post-Morph callout & leader-line fade-in pointing directly to target (zero ROI occlusion) | **Verified** (`validate.py` + landscape/portrait & same-side right-anchor tests + PowerPoint Slide Show MP4/keyframes) | [PCB detail slide](previews/image_morph_zoom_pair.jpg) · [Morph keyframes](previews/image_morph_zoom_pair_sequence.jpg) |
| `studio_product_hero` | A | `render_studio_product_hero()` + `render_baseline_product_cover()` (`components/product_hero_studio.py`) | Hardware product launches, dark-studio hero covers, before/after visual upgrades (reusable across any product image & focal point, optional dual-tone cool/warm rim lighting) | 16–20 independent editable layers: deep cyclorama backdrop, soft floor plane & light pool, dual blue-cyan radial backlights (`add_radial_glow`), optional opposite warm rim light, restrained circular optical focal ring overlapped by foreground product cutout, dual grounded shadows | **Verified** (`validate.py` + `qa_check.py` + PowerPoint 16.0 render) | [Sculpted hero comparison](previews/studio_product_hero.jpg) |
| `static_image_compositions` | S / A | `render_editorial_mask_slide()`, `render_layered_cutout_slide()`, `render_gradient_field_slide()` (`components/static_compositions.py`) | S for `editorial_mask` and `gradient_field`. A for `layered_cutout`, which requires a transparent cutout. | 1) Asymmetric Bezier/diagonal picture mask (`editorial_mask_commands` + `add_bezier_picture` focal crop); 2) Breakout transparent cutout with explicit `place_shape_zorder()` back/front depth layers; 3) Macro `add_picture_cover()` + directional gradient scrim + bold angled color field | **Verified** (`validate.py` + `qa_check.py` + PowerPoint 16.0 3-up render) | [Three image compositions](previews/static_image_compositions.jpg) |
| `gradient_mask_text_knockout` | A | `render_gradient_mask_text_knockout()` (`components/static_compositions.py`) | Photographic covers and section openers | PowerPoint MergeShapes Subtract produces editable path geometry. The COM pass restores the native gradient, independent photo and text layers, and exact layer order. | **Verified** (PowerPoint render, native path and alpha-stop inspection) | [Light mask](previews/gradient_mask_knockout_light.jpg) · [Warm mask](previews/gradient_mask_knockout_dark.jpg) |
| `native_business_table` | S | `render_native_table_slide()` (`components/business_layouts.py`) | Parameter comparisons, KPI details, and pricing matrices | Editable PowerPoint table with 0.75 pt horizontal rules and optional row or column highlight. | **Verified** (native table inspection and PowerPoint render) | [Business table](previews/native_business_table.jpg) |
| `comparison_columns` | S | `render_comparison_columns_slide()` (`components/business_layouts.py`) | Two- or three-option comparisons and recommendations | Editable cards with measured text, optional badges, and an accent border on the recommended option. | **Verified** (three-column recommendation and PowerPoint render) | [Comparison columns](previews/comparison_columns.jpg) |
| `closing_summary` | S | `render_closing_summary_slide()` (`components/business_layouts.py`) | Summary with up to three numbered takeaways, or minimal Q&A | Editable headline, takeaways and CTA, with a native radial glow for dark themes. | **Verified** (summary and minimal Q&A objects, summary PowerPoint render) | [Closing summary](previews/closing_summary.jpg) |
| `glassmorphism_showcase` | A | `render_glassmorphism_showcase_slide()` (`components/editorial_showcase.py`) | Hero/dual-card glassmorphism over luminous fluid/ambient scenes (`DeckTheme`-aware) | `add_glass_card(bg_image_path=...)` real backdrop Gaussian blur + micro-noise + 1pt luminous glass border + directional text readability scrim | **Verified** (ISO XSD + strict QA + PowerPoint 16.0 render) | [Glassmorphism showcase](previews/glassmorphism_showcase.jpg) |
| `geometric_collage` | A | `render_geometric_collage_slide()` (`components/editorial_showcase.py`) | Architectural/editorial photo mosaics (`triangle_x` 13-tile hourglass & `hex_cluster` 10-tile honeycomb) | `polygon_commands()` + `add_bezier_picture()` independent replaceable `<a:custGeom>` + `<a:blipFill>` polygons with focal-varied crops | **Verified** (ISO XSD + strict QA + PowerPoint 16.0 render) | [Triangle-X collage](previews/geometric_collage_triangle_x.jpg) · [Hex cluster](previews/geometric_collage_hex_cluster.jpg) |
| `magazine_interleave` | A | `render_magazine_interleave_slide()` (`components/editorial_showcase.py`) | Swiss-grid editorial covers, product/brand posters with 3D typography depth | `add_editorial_grid()` 12×6 Swiss grid + bold color block + `place_shape_zorder()` sandwiching cutout between giant solid back text & `style_run(hollow=True)` front stroke | **Verified** (ISO XSD + strict QA + z-order parity + PowerPoint 16.0 render) | [Magazine interleave](previews/magazine_interleave.jpg) |
| `morph_card_expand_pair` | A | `render_morph_card_expand_pair()` (`components/morph_patterns.py`) | 3-card overview drilling into a full-canvas deep dive with post-Morph metrics (`DeckTheme`-aware) | `tag_morph_pair()` (`!!MorphFocusCard`, `!!MorphFocusTitle`) + `p159:morph` (`byObject`) + `SlideTimeline` post-Morph detail fade-in | **Verified** (ISO XSD + `validate_morph_pairs` + PowerPoint COM `3954` + render) | [Morph card expand](previews/morph_card_expand.jpg) |
| `morph_parallax_pair` | A | `render_morph_parallax_pair()` (`components/morph_patterns.py`) | Cinematic 3-plane depth parallax storytelling across adjacent slides (`DeckTheme`-aware) | Far (`!!ParallaxBg*`), mid display (`!!ParallaxMidTitle`), and foreground cutout (`!!ParallaxHero`) with graded Δx/scale + post-Morph spec fade-in | **Verified** (ISO XSD + `validate_morph_pairs` + PowerPoint COM `3954` + render) | [Morph parallax](previews/morph_parallax_pair.jpg) |

Related resources
- Animation Sample Library (6 playable `.pptx` files + COM report): [animation_samples/INDEX.md](animation_samples/INDEX.md) · [com_verification_report.json](animation_samples/com_verification_report.json) · COM Auditor: [verify_animations_com.py](verify_animations_com.py)
- Design Principles & Theme Selection Matrix: [DESIGN_PRINCIPLES.md](DESIGN_PRINCIPLES.md) · Automated QA Auditor: [qa_check.py](qa_check.py)
- [Five-slide theme and component acceptance test](../tests/verify_batch3a.py)
- [Editorial showcase and Morph patterns acceptance test](../tests/verify_editorial_showcase.py)

---

## 2. Atomic OOXML & COM Effect Helpers

| Helper Function | Module & Mechanism | Parameters | Notes & Compatibility |
|---|---|---|---|
| `set_shape_reflection()` | `components/effects_3d.py` · Native `<a:reflection>` | `transparency_pct`, `size_pct`, `blur_pt`, `dist_pt` | Preserves existing `<a:outerShdw>`. Renders accurately in PowerPoint 2016+/365 and WPS. |
| `set_scene3d_perspective()` | `components/effects_3d.py` · Native `<a:scene3d>` on `spPr`/`grpSpPr` | `rot_x_deg` (`lon`), `rot_y_deg` (`lat`), `rot_z_deg` (`rev`), `fov_deg` (`fov`) | Renders true vanishing-point 3D rotation in PowerPoint 2016+/365. LibreOffice may flatten group 3D. |
| `set_slide_background_picture()` | `components/section_dividers.py` · Native `<p:bg><p:bgPr><a:blipFill>` | `slide`, `image_path`, `slide_w`, `slide_h` | Aspect-ratio-cropped slide background picture; required prerequisite for `useBgFill="1"`. |
| `set_shape_use_bg_fill()` | `components/section_dividers.py` · Native `<p:sp useBgFill="1">` | `shape` | True PowerPoint "幻灯片背景填充" — dragging the shape dynamically reveals underlying slide background. |
| `set_text_picture_fill()` | `components/section_dividers.py` · Native `<a:blipFill>` inside `<a:rPr>` | `run`, `slide`, `image_path` | Fills editable text glyphs natively with any image (no rasterization). |
| `apply_boolean_ops()` | `components/com_boolean_ops.py` · Windows PowerShell PowerPoint COM `MergeShapes` | `pptx_path`, `ops` (`giant_number_fragment`, `diagonal_combine_cutout`, generic `merge`) | Zero Python dependencies (uses built-in PowerShell COM). Produces true native `<a:custGeom>` boolean vector shapes. Requires Windows + Microsoft PowerPoint. |

---

## 3. Component Parameters & Usage Examples

### Deck themes and the primary slide master

Choose `KEYNOTE_OBSIDIAN` for a dark keynote, `EXECUTIVE_SLATE_LIGHT` for business reporting, `CULTURAL_XUAN_WARM` for a warm paper palette, or `ACADEMIC_MINIMAL` for research presentations. Pass `theme=` to the components for per-slide color and typography. Explicit arguments take precedence where offered. The themed milestone timeline, photo galleries, section dividers, navigation, quiz, and Morph story use their previous defaults when called without a theme.

```python
from components import EXECUTIVE_SLATE_LIGHT, apply_deck_theme_to_presentation

apply_deck_theme_to_presentation(prs, EXECUTIVE_SLATE_LIGHT)
```

Apply the theme to the presentation before saving to update its primary slide master's twelve color slots and major/minor Latin and East Asian fonts. Individual slides can use other component presets in the same presentation.

### Quick Import Pattern

```python
import sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches

SKILL_DIR = Path("<SKILL_DIR>").resolve()
sys.path.insert(0, str(SKILL_DIR))

from components import (
    render_crescent_photo_cascade,
    render_tilted_mosaic_wall,
    render_perspective_3d_wall,
    render_radial_donut_gallery,
)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank = prs.slide_layouts[6]
```

### Gradient mask text knockout

Add one knockout operation per slide. Use a one-based `slide_index`, a full-bleed photo, and a short title. `gradient_angle_deg` takes precedence over `gradient_direction`. Stops are `(position, color, opacity)` tuples with values from 0 to 100. Set `title_box` when a particular part of the photo should show through the title.

```python
from components import apply_boolean_ops, render_gradient_mask_text_knockout

operation = render_gradient_mask_text_knockout(
    slide, slide_index=1, image_path=photo, knockout_text="向光而行",
    subtitle="工业视觉试点", body="用稳定取像支持可靠判定。",
)
prs.save("deck.pptx")
apply_boolean_ops("deck.pptx", [operation])
```

The subtract step needs desktop PowerPoint on Windows. Edit the knockout via its native vector points. The photograph, eyebrow, subtitle, and body remain separate PowerPoint objects.

### Business layouts

- `render_native_table_slide()` accepts headers and rows of equal length. Row highlights are zero-based among data rows and column highlights are zero-based across the table. `col_widths` supplies relative widths within the 11.933-inch table.
- `render_comparison_columns_slide()` accepts two or three dictionaries with `title`, optional `subtitle`, `items`, and `badge`. `recommended_index` is zero-based.
- `render_closing_summary_slide()` supports `summary_cta` with up to three takeaways and `minimal_qa` for a headline, subtitle, and contact.

### Editorial showcase & Morph patterns

- `render_glassmorphism_showcase_slide()` supports 1 (`split_hero`) or 2 (`dual_cards`) frosted glass cards backed by `add_glass_card(bg_image_path=...)` or atmospheric radial orbs.
- `render_geometric_collage_slide()` accepts `pattern="triangle_x"` (13 staggered hourglass triangles) or `"hex_cluster"` (10 regular hexagons), keeping every polygon tile independently replaceable.
- `render_magazine_interleave_slide()` builds a 12×6 Swiss grid poster sandwiching a transparent cutout between solid `back_text` and `style_run(hollow=True)` `front_text`.
- `render_morph_card_expand_pair()` and `render_morph_parallax_pair()` tag all Morph actors (`!!MorphFocus*`, `!!Parallax*`), enable `p159:morph`, attach post-Morph `SlideTimeline` fades, and register pairs into an optional `MorphManifest` for `validate_morph_pairs()`.

### 3.1 `crescent_photo_cascade`
- **Core parameters**: `images: Sequence[str]` (auto-cycled to `count`), `title`, `subtitle`, `top_quote`, `accent_dark="50753D"`, `accent_light="82AF74"`, `bg_color="F6F9F4"`, `count=5`, `title_font="STXingkai"`, `body_font="STZhongsong"`.
- **Example**:
```python
render_crescent_photo_cascade(
    prs.slides.add_slide(blank),
    images=photo_list,
    title="步履不停",
    subtitle="旅行，就是一场不断遇见惊喜的接力……",
    top_quote="把沿途的风光，铺成一条通往远方的路",
    accent_dark="50753D",
    accent_light="82AF74",
)
```

### 3.2 `tilted_mosaic_wall`
- **Core parameters**: `images: Sequence[str]` (fills 14 visible cells in stepped 4×4 grid), `title`, `subtitle`, `accent_bg="B2C8A8"`, `bg_light="F1F5EE"`, `rot_deg=-18.0`, `title_font="STXingkai"`, `body_font="STZhongsong"`.
- **Example**:
```python
render_tilted_mosaic_wall(
    prs.slides.add_slide(blank),
    images=photo_list,
    title="绿意无界",
    subtitle="在广袤天地间，遇见最美的风景",
    rot_deg=-18.0,
)
```

### 3.3 `perspective_3d_wall`
- **Core parameters**: `images: Sequence[str]` (fills `rows × cols` grid), `title`, `body_text`, `eyebrow`, `accent_color="50753D"`, `mid_color="FAF7EE"`, `rows=4`, `cols=5`, `x_rot_deg=30.0`, `fov_deg=85.0`, `title_font="STXingkai"`, `body_font="STZhongsong"`.
- **Example**:
```python
render_perspective_3d_wall(
    prs.slides.add_slide(blank),
    images=photo_list,
    title="行摄\n山海",
    body_text="从飞瀑流泉的磅礴，到绿水青山的静谧……",
    x_rot_deg=30.0,
    fov_deg=85.0,
)
```

### 3.4 `radial_donut_gallery`
- **Core parameters**: `images: Sequence[str]` (fills `segments` annular sectors), `hub_title`, `eyebrow`, `pill_text`, `headline`, `tags` (tuple of up to 4 short strings), `body_text`, `accent_dark="4D7240"`, `accent_mid="6B8F5B"`, `segments=4`, `title_font="STXingkai"`, `body_font="STZhongsong"`.
- **Example**:
```python
render_radial_donut_gallery(
    prs.slides.add_slide(blank),
    images=photo_list,
    hub_title="寻迹\n自然",
    pill_text="跨越山海，感受生命的律动",
    headline="逃离城市喧嚣\n邂逅山水间的治愈时光",
    tags=("暮色苍茫", "林间探秘", "喀斯特画卷", "竹海听风"),
    segments=4,
)
```

### 3.5 Section Dividers (`14.jpg`–`21.jpg`)

```python
from components import (
    apply_boolean_ops,
    render_diagonal_cutout_text_divider,
    render_frosted_step_curtain_divider,
    render_giant_number_split_divider,
    render_nested_diamond_window_divider,
)

com_ops = []
com_ops.append(render_giant_number_split_divider(prs.slides.add_slide(blank), slide_index=1, image_path=hero, number_text="5", accent_color="B36A3E"))
com_ops.append(render_diagonal_cutout_text_divider(prs.slides.add_slide(blank), slide_index=2, image_path=hero, cutout_text="PART 5", accent_color="B36A3E"))
render_nested_diamond_window_divider(prs.slides.add_slide(blank), image_path=hero, chapter_num="05", accent_color="8C5638")
render_frosted_step_curtain_divider(prs.slides.add_slide(blank), image_path=hero, chapter_num="05", accent_color="B36A3E")

prs.save("deck.pptx")
apply_boolean_ops("deck.pptx", com_ops)  # executes native PowerPoint MergeShapes on Slides 1 & 2
```

---

## 4. Compatibility & Limitations

- **Canvas Assumption**: Designed for standard 16:9 widescreen (`13.333" × 7.5"`).
- **Editability**: Every photo is a native shape with `<a:blipFill>` (users can right-click → *Change Picture* or *Crop* in PowerPoint); every text block, bar, pill, and crescent arc is an independent editable PowerPoint shape.
- **Fonts**: Defaults to Windows-bundled `STXingkai` (华文行楷) + `STZhongsong` (华文中宋). Override `title_font` / `body_font` per brand/theme, and rely on `ooxml_visual_kit.py`'s `fontTools` glyph checker when using rare CJK characters.
- **3D Rendering**: `perspective_3d_wall` uses native `<a:scene3d>` on `<p:grpSpPr>`. It renders accurately in Microsoft PowerPoint 2016/2019/2021/365 on Windows/macOS; LibreOffice Impress and some web viewers may flatten group 3D perspective.
- **Verification scripts**. Run the corresponding standalone script under [tests/](../tests/) after changing a component. PowerPoint is required for the section-divider and P0 checks.
