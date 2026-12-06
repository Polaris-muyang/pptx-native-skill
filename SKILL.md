---
name: pptx-native
description: "Create or edit PowerPoint files when the work needs native editable shapes, complex animations or Morph, direct OOXML control, or scriptable template editing, text extraction, validation, splitting, or merging. Use for precise .pptx/.potx changes and native PowerPoint verification."
license: Complete terms in LICENSE.txt
---

# PPTX Native Visual, Motion & Editing Skill

A `.pptx` is an ISO/IEC 29500 OOXML package. For shell commands, set `SKILL_DIR` to the absolute directory containing this file. Quote both the script and the input paths. In PowerShell use `"$SKILL_DIR/scripts/verify_deck.py"` with `$SKILL_DIR` set to that directory.

## When to use alongside other skills

| Skill / Tool | Primary role |
|---|---|
| **pptx-native** (this skill) | Native PowerPoint construction and precise file work. Use for DrawingML visuals, Morph and triggered animations, narrowly scoped template edits, slide selection/merge, and native verification. |
| **External image generator (optional)** | Produce raster source assets such as photography, illustrations, and transparent cutouts. Place the resulting artwork in the deck and author slide text, data, and animation in this skill. |

Select one presentation route below and invoke an external image-generation tool only at the specific asset step that requires bespoke raster artwork.

## Route Selection

| Route | When to Use | Primary Toolchain | Reference |
|---|---|---|---|
| **1. High-Craft Visual / Keynote / Editorial / Motion Deck (Default for new decks)** | Keynote talks, editorial/storytelling decks, visual showcases, dark/cinematic decks, interactive courseware, native Morph/motion, or bespoke layouts | `python-pptx` + `scripts/ooxml_visual_kit.py` + `scripts/ooxml_motion_kit.py` + `components/` | [`references/visual-design-engine.md`](references/visual-design-engine.md) · [`references/typography-motion-guide.md`](references/typography-motion-guide.md) · [`components/INDEX.md`](components/INDEX.md) |
| **2. Standard Structured Corporate Deck** | Multi-layout corporate decks built on `pptxgenjs` themes, placeholders, sections, and standard charts/tables | `pptxgenjs` + `scripts/apply_theme.js` | [`references/pptxgenjs-guide.md`](references/pptxgenjs-guide.md) |
| **3. Edit Existing Deck / Template (`.pptx` / `.potx`)** | Modifying, filling, splitting, or combining an existing presentation or template | `thumbnail.py`, `slide_text.py`, `unpack.py`, `repack.py`, `split_merge.py`, `verify_deck.py` | [Editing guide](references/editing-guide.md) |

---

## Route 1: High-Craft Visual & Motion Deck (Actionable Workflow)

Use the following workflow for native editable decks and record the renderer and checks that actually ran.

### Step 0 — Lock a 6-Line Visual Calibration Brief (Before Art or Code)
Before generating artwork or writing slide code, lock a concrete 6-line brief so subject matter, palette, photography, and motion never clash (e.g., never pair industrial engineering copy with classical calligraphy/rice-paper styling):
1. **Audience & venue**: Who reads/watches it, projected Keynote vs. read-ahead deck (sets text density).
2. **Visual mood (2–3 concrete cues)**: Material, lighting, and contrast language (e.g. *dark optical glass, brushed copper rim light, Swiss vermilion grid*) — avoid vague words like "modern/professional".
3. **Locked palette (`DeckTheme`)**: Pick one preset or custom `DeckTheme` (70% ground / 20% surface / 10% accent) and keep it consistent across the deck.
4. **Typography voice**: Match font personality to subject matter (bold geometric sans for hardware/tech, Song/serif for editorial/culture).
5. **Cohesive imagery direction**: When generating raster artwork with an external image tool, lock one lighting/lens/material prompt recipe (and reference-image chaining where supported) so all photos look shot by the same photographer; verify dark-on-light or light-on-dark contrast before placing knockout or overlay text.
6. **Signature techniques (pick 1–2 max)**: Choose at most 1–2 hero visual/motion devices for the deck (e.g. frosted glass cards + parallax Morph, or geometric collage + knockout divider), keeping data/content slides clean with generous breathing room.

### Step 1 — Plan Visual System & Pick Verified Components
Use the [design principles](components/DESIGN_PRINCIPLES.md) and the [component registry](components/INDEX.md#1-layout-components-registry) to turn the Step 0 brief into a slide plan. Start from `KEYNOTE_OBSIDIAN`, `EXECUTIVE_SLATE_LIGHT`, `CULTURAL_XUAN_WARM`, or `ACADEMIC_MINIMAL` in [the theme module](components/deck_theme.py), adapting the `DeckTheme` palette and fonts to match the client's brand or topic when appropriate. Pass it as `theme=` and run `apply_deck_theme_to_presentation(prs, theme)` to sync the native slide master.

> **Context hygiene**: Look up exact function signatures and defaults in [`components/SIGNATURES.md`](components/SIGNATURES.md) — do **not** read full `.py` source files (`ooxml_visual_kit.py`, `ooxml_motion_kit.py`, `data_viz_layouts.py`, etc.) unless debugging a traceback. When picking stock images from a large JSON catalog, filter by `category`/`tone` via a 1-line Python command instead of reading the entire JSON file.

#### S-Tier (default automatic selection)

Build 70%–80% of the deck around these general-purpose, cross-platform components written in pure OOXML.

- Data and timelines use `render_bento_kpi_grid`, `render_executive_chart_insight`, `render_before_after_chart_takeaway`, and `render_milestone_timeline`.
- Business slides and chapter breaks use `render_native_table_slide`, `render_comparison_columns_slide`, `render_closing_summary_slide`, and `render_frosted_step_curtain_divider`.
- For the S-tier variants of `static_image_compositions`, use `render_editorial_mask_slide` or `render_gradient_field_slide`. Use `render_step_reveal_flow` for progressive processes and `auto_choreograph_slide` for restrained native entrances.

#### A-Tier (signature techniques, 1–2 per deck)

When the deck needs a signature technique, choose 1–2 in the Step 0 visual brief and confirm the prerequisites.

- Transparent cutouts suit `render_layered_cutout_slide` (the A-tier variant of `static_image_compositions`), `render_magazine_interleave_slide`, and `render_studio_product_hero` (with `render_baseline_product_cover` for comparison).
- Use a high-contrast or luminous backdrop for `render_glassmorphism_showcase_slide`. Supply a full-slide photo for the backdrop blur variant or `render_nested_diamond_window_divider`.
- Prepare a coordinated photo set or intentional crops for `render_geometric_collage_slide`, `render_crescent_photo_cascade`, `render_tilted_mosaic_wall`, and `render_radial_donut_gallery`.
- Use Windows desktop PowerPoint COM for the native Boolean geometry in `render_gradient_mask_text_knockout`, `render_giant_number_split_divider`, and `render_diagonal_cutout_text_divider`.
- Assign the destination slides for `render_interactive_toc_slide` and `add_interactive_nav_bar`, then test the links in Slide Show.
- For Morph, use adjacent slides and check playback in a Morph-capable desktop PowerPoint Slide Show. Reuse the source photo for `render_image_morph_zoom_pair`, supply a transparent foreground for `render_morph_parallax_pair`, and preserve the generated match pairs for `render_morph_card_expand_pair` and `render_morph_story_sequence`.

#### B-Tier (development library, manual selection only)

- Use `render_perspective_3d_wall` only when the user explicitly requests it for desktop PowerPoint. LibreOffice and web viewers may flatten the 3D perspective.
- Reserve `render_quiz_answer_reveal_slide` for an explicitly requested classroom Q&A workflow or prototyping. `render_hanzi_stroke_order_slide` is deprecated and excluded from formal deliverables.

### Step 2 — Acquire Deck Backgrounds & Content Imagery (After Outline Lock)
Once the slide outline and Step 0 visual brief are locked, list all visual slots and collect assets into the project's `assets/` folder before coding slides:
- **Deck backgrounds & visual tone (optional AI-generated imagery)**: When bespoke backgrounds or transparent cutouts are needed, generate 1 cohesive 16:9 hero backdrop and 1–2 style-matched low-contrast interior backgrounds (or transparent-background cutouts) using your preferred image-generation tool. For content-slide backgrounds, require minimal texture, low contrast, no distracting subjects, and ≥80% clean reading area.
- **Content illustrations & real-world subjects (web-sourced or local library first)**: For real landmarks, products, people, or industry photography, collect watermark-free high-resolution photos (≥1200 px wide; ≥1600 px for full-bleed) into `assets/` first; fall back to generated imagery if unavailable, watermarked, or blocked.
- **Verify every asset before placement**: Confirm every downloaded/generated file is a valid high-res image and inspect it via `read_file` for watermarks, resolution, and mood fit. Never bake slide titles or body text into images — all text, charts, and shapes stay 100% native editable.

### Step 3 — Generate the Deck (`python-pptx` + Visual & Motion Kits)
- Canvas: standard widescreen `13.333" × 7.5"`.
- **Typography & Overflow Prevention**: Use `add_styled_textbox()` / `style_run()` (`ooxml_visual_kit.py`) for dual CJK+Latin pairing, text gradients, shadows, glows, and `fontTools` rare-CJK fallback. For fixed-box long titles or dense body text, call `measure_text_box()` first to check estimated line count, required height, and overflow before committing coordinates.
- **Native Visual Effects & Static Image Composition**: Use `set_gradient_fill()`, `set_radial_gradient_fill()`, `set_soft_edge()`, `add_radial_glow()`, `set_shape_shadow()`, `add_gradient_scrim()`, `add_environment_lighting()`, `add_glass_card()`, `add_editorial_grid()`, `polygon_commands()`, `fade_image_alpha()`, `add_bezier_shape()`, `add_bezier_picture(..., zoom, place_x, place_y)`, `add_picture_cover()`, `compute_focal_crop()`, `editorial_mask_commands()`, `style_run(..., hollow=True)`, and `place_shape_zorder()` to build natural/stage lighting, frosted glassmorphism, geometric photo collages, Swiss editorial interleaves, and gradient-blended compositions while keeping images replaceable.
- **Native Motion & Morph**: Use `SlideTimeline(slide)`, `set_slide_transition()`, `tag_morph_pair()`, and `validate_morph_pairs()` (`ooxml_motion_kit.py`) — see [`references/typography-motion-guide.md`](references/typography-motion-guide.md).
- **Gradient text knockout**. Collect the operation returned by `render_gradient_mask_text_knockout()`, save the deck, then call `apply_boolean_ops()` with the collected operations. Windows PowerPoint subtracts the letter shapes and the helper restores the gradient stops and layer order.
- **Picture Morph QA.** For a photo moving into a showcase frame, follow the [picture Morph flicker checks](references/typography-motion-guide.md#picture-morph-flicker) and inspect the full transition in PowerPoint Slide Show.
- **Speaker Notes**: Always write notes via `slide.notes_slide.notes_text_frame.text = "..."`, never as on-slide text boxes.

### Step 4 — Verify and inspect the deck

Run the package and editable-content checks, extract slide text and notes, then inspect the contact sheet and slide images.

```bash
python "$SKILL_DIR/scripts/verify_deck.py" output.pptx --text-out extracted.md --render-dir previews
# Add these for native animation readback when desktop PowerPoint is available.
python "$SKILL_DIR/scripts/verify_deck.py" output.pptx --render-dir previews --backend powerpoint --com
```

Inspect `previews/overview.png` and the individual slides. For triggers or Morph, inspect the actual slide show when visual behavior matters. LibreOffice renders static previews. Describe that result as a fallback when used.

Deliver the editable `.pptx` and a short verification note by default. Export a video or animated GIF when the user requests it as a deliverable.

---

## Route 2: Standard Structured Corporate Deck (`pptxgenjs`)

For a structured deck with Node.js `pptxgenjs` themes, placeholders, and sections, read [the PptxGenJS guide](references/pptxgenjs-guide.md), apply the theme with `scripts/apply_theme.js`, and run `verify_deck.py`.

---

## Route 3: Edit Existing Decks & Templates (`.pptx` / `.potx`)

Read [the editing guide](references/editing-guide.md). Inspect the input first, use `split_merge.py` for slide selection or merge, and use `unpack.py` / `repack.py` for targeted changes to package parts. Run `verify_deck.py` on the new file and pass `--original` for a targeted edit of an existing deck.

---

## Scripts & Tools Reference

| Script | Purpose |
|---|---|
| `scripts/ooxml_visual_kit.py` | Native DrawingML curves, `polygon_commands()`, `add_glass_card()`, `add_editorial_grid()`, `fade_image_alpha()`, `editorial_mask_commands()`, `compute_focal_crop()`, `add_picture_cover()`, `add_bezier_picture()`, `place_shape_zorder()`, text gradients/strokes/`hollow`/glow/shadows, `measure_text_box()`, radial gradients, `set_soft_edge()`, `add_radial_glow()`, `add_environment_lighting()`, OpenCV cutout, textures |
| `scripts/ooxml_motion_kit.py` | Native `<p:timing>` animations (`fade_in`/`out`, `fly_in`/`out`, `float_in`/`out`, `wipe_in`/`out`, `zoom_in`/`out`, `pulse`, `dim_emphasis`, `color_emphasis`, `grow_shrink`, `spin`, `motion_path`, `add_trigger`, `animate_by_paragraph`, `animate_chart`), transitions (`fade`/`push`/`wipe`/`morph`), `tag_morph_pair()`, `validate_morph_pairs()`, `MorphManifest` |
| `scripts/doctor.py` | Read-only environment check for Python packages, CJK/Latin fonts, PowerPoint COM registration, LibreOffice, Poppler, and Route 2 Node tools |
| `components/INDEX.md` | Catalog of native slide components, experimental components, and 3D/COM helpers |
| `components/qa_check.py` | Editability, links, animation targets, Morph pairs, and image/font audit with optional `--strict` |
| `components/verify_animations_com.py` | Windows Microsoft PowerPoint COM animation, trigger & Morph transition verifier |
| `scripts/render_slides.py` | PNG renderer and contact-sheet builder. Select PowerPoint, LibreOffice + Poppler, or automatic fallback. |
| `scripts/unpack.py` / `scripts/repack.py` | Extract into a new edit directory and rebuild the package with `[Content_Types].xml` first |
| `scripts/split_merge.py` | Select or split slides and merge same-size editable presentations |
| `scripts/verify_deck.py` | Combined structural, editable-content, optional rendering and native animation verification |
| `scripts/office/validate.py` | ISO/IEC 29500 OOXML schema, relationship, content-type, chart & slide validator |
| `scripts/slide_text.py` | Extracts all slide titles, text, tables, charts, alt text & speaker notes as Markdown |
| `scripts/thumbnail.py` | Labeled slide grid generator for template inspection |
| `scripts/add_slide.py` / `scripts/clean.py` | Safe slide duplication and orphan media/rel cleanup |
| `scripts/apply_theme.js` | Applies theme colors & names to `pptxgenjs` structured decks |
| `scripts/office/soffice.py` | LibreOffice headless wrapper (fallback for non-Windows hosts) |

The [examples](examples/) build demonstration decks under `examples/output/`. Run each regression script directly from [tests/](tests/). The section-divider and P0 regressions use desktop PowerPoint; test assets and outputs are created in temporary directories.

---

## Core Design Discipline (All Routes)

- **One core message per slide**; vary layouts across consecutive slides.
- **No decorative AI-filler clichés**: never add accent underlines under titles, full-width header/footer color bars, or single-side edge stripes on cards.
- **No-photo / explanatory slide anti-template rule**: avoid stacking identical rounded-rectangle cards across 2+ consecutive text slides. For text-heavy or explanatory slides without photography, prefer **open unboxed typography** structured by `0.5 pt` hairline dividers, strong **typographic visual anchors** (`72–130 pt` hero numerals, subtle `6–10%` watermark display words, or asymmetric `3:7` split columns), and **subtle canvas atmosphere** (a low-contrast `--ref` texture backdrop, `5–7%` editorial grid, or soft `10–16%` ambient lighting) instead of flat bare canvases; compose freely with primitives rather than forcing every text page into a boxed `render_*` template.
- **Avoid hard photo-to-text seams on editorial/scenic slides**: when placing a reading zone next to a scenic photo, blend the boundary softly with `add_gradient_scrim()` (solid ground → 0% alpha) or `fade_image_alpha()` (preserves textured paper/slate backdrops) instead of cutting the slide down the middle with a hard 90° vertical edge (unless doing an intentional Swiss color-block poster).
- **Typography and contrast**. Use 36 pt or larger for Keynote covers and display type. For business information slides, use 26–32 pt for slide headings and 12–16 pt for body text, with the lower end for dense cards as described in [the design principles](components/DESIGN_PRINCIPLES.md). Check contrast and text fit in the rendered slides.

## Dependencies

`python-pptx`, `Pillow`, `lxml`, `defusedxml`, `numpy`, and `fontTools` (Python). Install `opencv-python` for automated cutouts. Static preview uses Windows desktop PowerPoint or LibreOffice with Poppler `pdftoppm`. Native animation readback uses desktop PowerPoint. Route 2 uses `pptxgenjs`, `react-icons`, and `sharp`.
