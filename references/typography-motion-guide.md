# Native Typography, Element Animation & Slide Transition Guide

This reference documents the upgraded **Native Typography**, **Native Animation (`<p:timing>`)**, and **Native Slide Transition (`<p:transition>`)** capabilities integrated into the local `pptx` skill (`scripts/ooxml_visual_kit.py` and `scripts/ooxml_motion_kit.py`).

---

## 1. Minimalist Keynote Design Philosophy (Default Aesthetic)

Default to **minimalist spoken-keynote slides**, never dense document slides:
- **One core idea per slide**: anchor each slide on a single visual subject, data wave, or short thesis statement.
- **Keywords + visuals over prose walls**: keep generous negative space so typography and motion breathe.
- **Purposeful motion only**: animations and transitions must guide audience attention and narrative pacing — never pile every effect onto a single slide.
- **100% native editable**: text, gradients, animations, and transitions compile to ISO/IEC 29500 OOXML (never GIF/video/rasterized text workarounds).

---

## 2. Native Typography Capabilities (`scripts/ooxml_visual_kit.py`)

All features compile to native DrawingML `<a:rPr>` and remain editable in PowerPoint:

| Capability | API Parameter / Function | XML Mechanism |
|---|---|---|
| **Linear / Dual-Color Text Gradient** | `grad_stops=[(0,"FFFFFF",100),(100,"5BC8DC",100)]`, `grad_angle` | `<a:gradFill>` inside `<a:rPr>` |
| **Text Outline & Hollow Display** | `stroke_color`, `stroke_pt`, `stroke_alpha`, `hollow=True` | `<a:ln>` + `<a:noFill/>` |
| **Text Opacity** | `text_alpha_pct=10` (e.g., background watermark) | `<a:solidFill><a:srgbClr><a:alpha>` |
| **Subtle Native Glow & Shadow** | `glow={"radius_pt": 8, "color": "5BC8DC", "alpha_pct": 28}`, `shadow={...}` | `<a:effectLst><a:glow>` + `<a:outerShdw>` |
| **Tracking, Line & Paragraph Spacing** | `tracking_pt`, `line_spacing`, `space_before_pt`, `space_after_pt` | `rPr@spc` + `<a:pPr>` |
| **CJK + Latin Dual Font Pairing** | `ea_font="Noto Serif SC Black"`, `latin_font="Constantia"` | `<a:ea>` + `<a:latin>` |
| **Rare-CJK Missing-Glyph Detection & Fallback** | `check_font_coverage()`, `resolve_safe_cjk_font()`, `auto_fallback=True` | `fontTools.ttLib.TTFont` cmap verification |

---

## 3. Native Element Animations (`scripts/ooxml_motion_kit.py`)

Use `SlideTimeline(slide)` to author real PowerPoint animations that appear in the **Animation Pane** and remain fully editable:

```python
from ooxml_motion_kit import SlideTimeline, set_slide_transition, tag_morph_pair

tl = SlideTimeline(slide)
tl.add(title, "float_in", trigger="with_previous", dur_ms=650, delay_ms=150, direction="up")
tl.add(art, "wipe_in", trigger="after_previous", dur_ms=700, direction="left")
tl.animate_by_paragraph(bullets, effect="float_in", first_trigger="on_click",
                        subsequent_trigger="after_previous", dur_ms=480, stagger_delay_ms=180)
tl.add(node, "motion_path", trigger="with_previous", dur_ms=1300,
       path_str="M 0 0 C 0.16 -0.18 0.34 0.06 0.56 -0.26")
tl.add(old_label, "fade_out", trigger="on_click", dur_ms=350)
tl.add(old_bar, "wipe_out", trigger="with_previous", dur_ms=450, direction="right")
tl.add(old_badge, "zoom_out", trigger="after_previous", dur_ms=400)
tl.add(metric, "pulse", trigger="after_previous", dur_ms=500, delay_ms=120)
# Interactive on-shape-click trigger (<p:interactiveSeq>)
tl.add_trigger(reveal_btn, answer_card, "zoom_in", trigger="on_click", dur_ms=450)
tl.apply()
```

- **Entrances**: `fade_in`, `fly_in` (`bottom|top|left|right`), `float_in` (`up|down`), `wipe_in` (`left|right|up|down`), `zoom_in`
- **Exits**: `fade_out`, `wipe_out` (`left|right|up|down`), `zoom_out`
- **Emphasis**: `pulse`, `grow_shrink` (`scale_pct`, `auto_reverse`), `spin` (`scale_pct` = degrees)
- **Motion Paths**: `motion_path` (linear `M 0 0 L dx dy` or cubic Bezier `M 0 0 C ...` in relative slide coordinates)
- **By-Paragraph Reveal**: `animate_by_paragraph()` targeting native `<p:pRg st="i" end="i"/>` + `<p:bldP build="p"/>`
- **Group Choreography**: `add_group_reveal(shapes, effect="float_in", stagger_ms=120, dur_ms=450)`
- **Interactive Click Triggers**: `add_trigger(trigger_shape, target_shape, effect, ...)` compiling native `<p:cTn nodeType="interactiveSeq">`
- **Triggers**: `on_click`, `with_previous`, `after_previous` with exact `dur_ms` and `delay_ms`

---

## 4. Native Slide Transitions (`scripts/ooxml_motion_kit.py`)

```python
set_slide_transition(slide, "fade", duration_ms=700)
set_slide_transition(slide, "push", duration_ms=750, direction="l")
set_slide_transition(slide, "wipe", duration_ms=700, direction="r")
set_slide_transition(slide, "morph", duration_ms=1000, morph_option="byObject")
```

- **Cross-Slide Shared Elements for Morph**: Call `tag_morph_pair(shape, "HeroPortal")` on corresponding objects across consecutive slides — sets `shape.name = "!!HeroPortal"`, which PowerPoint Morph uses to smoothly interpolate position, size, rotation, and geometry.
- **Declared Morph Pair Validation**: Before saving, declare required pairs with `MorphManifest()` or `validate_morph_pairs(prs, [(1, 2, "HeroPortal"), (2, 3, "HeroPortal")], strict=True)` to catch misspelled names, missing counterparts, same-slide duplicates, or a destination slide missing `morph` transition — while still permitting undeclared single-sided `!!*` objects that intentionally fade in/out.
- **Known Compatibility Notes**:
  - `morph` (`p159:morph`) is natively supported in Microsoft PowerPoint 2019 / 2021 / 365 (verified on Office 16 Build 20625) and gracefully falls back to `fade` via `<mc:AlternateContent>` on older PowerPoint / LibreOffice versions.
  - Complex 3D/GPU transitions (e.g., Origami, Curtains, Fracture) are proprietary binary-backed presets not standardized in base ISO OOXML and are intentionally excluded in favor of clean keynote transitions (`fade`, `push`, `wipe`, `morph`).

### Picture Morph flicker

A photo can dim and jump back to full brightness midway through a valid Morph. In the industrial camera sample, an incoming showcase frame had a dark solid fill and shadow behind the photo on the destination slide. Removing the fill and shadow fixed the dip in an otherwise identical PowerPoint Slide Show comparison. See [the corrected generator](../examples/build_industrial_camera_deck.py).

- For a pure move or scale, use the same native picture, `!!name`, crop and aspect ratio on both slides. For a deliberate zoom into a detail, verify the intended crop changes in playback.
- Use an outline-only incoming frame when it overlaps the moving photo. Set `frame.fill.background()`, apply the border with `set_line_style()`, and set `frame.shadow.inherit = False` on a newly created frame. For an existing frame, also remove any explicit shadow. If the design needs a filled panel, try a shared background that persists through both slides or reveal the panel after the transition behind the photo, then verify the result.
- Run the full transition in PowerPoint Slide Show and watch the shared photo and its edges through the midpoint and landing. Schema, Morph pairing, COM properties and endpoint PNGs verify different aspects of the file. If a flash persists, inspect consecutive frames around the reported moment from existing evidence or sample the live show. Isolate the overlapping frame or effect and replay the original and revised slides.

---

## 5. Verification Checklist

1. Run `python scripts/office/validate.py deck.pptx` → confirm `All validations PASSED!`.
2. On Windows with PowerPoint installed, verify `SlideShowTransition` and `TimeLine.MainSequence` via COM and render HD PNGs with `python scripts/render_slides.py deck.pptx --out previews/ --sheet overview.png`.
3. Visually inspect rendered PNGs via `read_file` before delivery.
