# High-Craft Visual Design Engine (`ooxml_visual_kit.py`)

This reference extends the `pptx` skill with **native PowerPoint DrawingML** capabilities for editorial, exhibition, product-launch, and non-rectangular visual storytelling — while keeping **every text box, vector curve, and image 100% editable inside PowerPoint**.

---

## 1. Core Visual Design Principles (Anti-Template Rules)

1. **Break Rectangular Monotony with Organic Boundaries**: Use cubic Bezier waves, diagonal fluid bands, or organic blobs (`<a:custGeom>`) to clip landscape/editorial photos (`add_bezier_picture`) instead of dropping rectangular images onto flat slides.
2. **Create Real Foreground / Midground / Background Z-Depth**: Layer transparent foreground cutouts (`auto_cutout_foreground`) or oversized display numerals **across** curve boundaries so subjects break out of containers into negative space.
3. **Avoid Mechanical Card Grids & Rigid 50/50 Splits**: Never default to uniform rounded-rectangle cards or identical left-text/right-image boxes. Use asymmetric focal hierarchy, scale contrast (e.g., 64–130pt display anchor vs. 14–16pt quiet prose), and generous breathing room.
4. **Restraint Over Effect Piling**: Choose **1–2 signature techniques per slide** driven by the content:
   - *Cultural / Heritage / Editorial* → tactile paper texture + Bezier wave photo mask + foreground cutout + calligraphic gradient title + red seal.
   - *Tech / Product Launch* → dark slate grain + diagonal fluid Bezier gradient + translucent glass wave + metallic gradient headline + tracked Latin eyebrow.
   - *Magazine / Narrative* → alabaster linen + off-canvas organic Bezier blob photo + hollow stroked display numeral crossing the edge.
   - *Data / Trend Insight* → smooth cubic Bezier area waves with vertical alpha-gradient fill + giant gradient hero metric + floating unboxed peak annotations.
5. **Editable-First Asset Policy**: You may call image generation tools to create raw photographic scenes, tactile textures, or studio-background subjects for cutout, **but never rasterize an entire slide (with baked-in text) as the default PPTX deliverable**.

---

## 2. Reusable Toolkit (`scripts/ooxml_visual_kit.py`)

Import directly from `<skill_dir>/scripts`:

| Capability | Function | Native DrawingML Mechanism |
|---|---|---|
| **Cubic Bezier Shape / Ribbon** | `add_bezier_shape(slide, x, y, w, h, commands, ...)` | `<a:custGeom>` + `<a:cubicBezTo>` (editable via PowerPoint *Edit Points*) |
| **Bezier Picture-Fill Mask** | `add_bezier_picture(slide, img_path, x, y, w, h, commands, focal_x, focal_y)` | `<a:custGeom>` + `<a:blipFill>` + aspect-ratio-safe `<a:srcRect>` (zero stretching) |
| **Parametric Curves** | `wave_band_commands`, `single_wave_curve_commands`, `diagonal_fluid_commands`, `organic_blob_commands`, `smooth_area_wave_commands` | Normalized `[0..1]` cubic Bezier paths |
| **Rich Native Typography** | `add_styled_textbox` / `style_run` | `<a:gradFill>` text gradient, `<a:ln>` outline / `hollow=True` stroked type, `<a:outerShdw>`, `spc` tracking, dual `<a:ea>` (CJK) + `<a:latin>` font pairing |
| **Alpha Gradient Scrims** | `add_gradient_scrim`, `set_gradient_fill`, `set_shape_shadow` | Multi-stop `<a:gradFill>` with per-stop `<a:alpha>` |
| **Auto Foreground Cutout** | `auto_cutout_foreground(src, out, mode, keep_largest_n, remove_interior_bg)` | OpenCV `border` flood-fill (best for solid/white/dark studio bg + `keep_largest_n=1` + `remove_interior_bg=True`) or `grabcut` |
| **Tactile Texture Backgrounds** | `make_texture_bg(out, style="paper"|"dark_slate"|"alabaster", base_hex)` | Procedural high-res paper fibers / slate grain / alabaster linen |

### Cutout Best Practice
- For **razor-sharp, artifact-free cutouts**, use subjects on a uniform light/dark/chroma studio background with `mode="border", keep_largest_n=1, remove_interior_bg=True`.
- Verify every generated cutout PNG visually before placing it on a slide.

### CJK Font Safety Rule
- Always check glyph coverage for rare CJK characters (e.g., `祇`, `荼`, `郁`, `垒`) before finalizing display fonts — `Noto Serif SC Black` and `STZhongsong` have full CJK coverage on Windows, whereas trimmed TTFs can silently fall back to SimSun.

---

## 3. Mandatory Render → Visual Inspect → Iterate Loop

Code execution succeeding is **never** proof of visual quality. Always run:

```bash
# 1. Validate ISO/IEC 29500 OOXML integrity (prevents PowerPoint repair dialogs)
python <skill_dir>/scripts/office/validate.py output.pptx

# 2. Render true-to-PowerPoint HD PNGs + contact sheet (Windows PowerPoint COM)
python <skill_dir>/scripts/render_slides.py output.pptx --out previews/ --width 1920 --height 1080 --sheet overview.png
```

Inspect every rendered PNG directly with `read_file`, checking for:
1. Cutout edge cleanliness (stray specks or interior background pockets)
2. Text overflow, orphan characters, or mid-word Chinese/English line splits
3. Curve/line collisions with text or low-contrast overlaps
4. Image aspect ratio integrity inside Bezier masks
5. Font fallback or inconsistent stroke weights

Fix all visual defects in the generator script, re-validate, and re-render until every slide passes visual inspection.
