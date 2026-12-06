# PPTX Public API Signatures (Compact Reference)

> **Context-saving rule**: Look up exact parameter names here. Do **not** read full .py source files unless debugging a traceback.
> Import components via rom components import ...; import visual/motion primitives via rom ooxml_visual_kit import ... and rom ooxml_motion_kit import ... (with SKILL_DIR and SKILL_DIR/scripts on sys.path).

## components/animation_choreographer.py
- auto_choreograph_slide(slide, style='business', transition='fade', transition_ms=650, max_animated_elements=7) — Automatically assign purposeful, restrained native animations to a slide based on

## components/business_layouts.py
- render_native_table_slide(slide, *, title, headers, rows, eyebrow='', footnote='', highlight_col=None, highlight_row=None, col_widths=None, theme=None) — Render an editable native table. Highlights use zero-based data indices.
- render_comparison_columns_slide(slide, *, title, columns, eyebrow='', takeaway='', recommended_index=None, theme=None) — Render two or three comparison columns with an optional recommendation.
- render_closing_summary_slide(slide, *, headline, subtitle='', takeaways=(), contact='', mode='summary_cta', theme=None) — Render a numbered closing summary or a minimal Q&A slide.

## components/com_boolean_ops.py
- apply_boolean_ops(pptx_path, ops) — Apply PowerPoint MergeShapes to a staged copy, then replace the input.

## components/data_viz_layouts.py
- render_bento_kpi_grid(slide, eyebrow, title, hero_card, sub_cards, dark_mode=None, bg_color=None, accent_color=None, accent_color_2=None, title_font=None, body_font=None, latin_font=None, title_size_pt=None, top_offset=0.0, theme=None) — Render an asymmetric Bento Grid slide:
- render_executive_chart_insight(slide, eyebrow, title, categories, series_list, insights, chart_type='column', dark_mode=None, bg_color=None, palette=None, title_font=None, body_font=None, latin_font=None, title_size_pt=None, top_offset=0.0, theme=None) — Render a conclusion-first executive data slide:
- render_milestone_timeline(slide, eyebrow, title, milestones, focus_index=-1, dark_mode=None, bg_color=None, accent_color=None, accent_color_2=None, title_font=None, body_font=None, top_offset=0.0, track_style='wave', *, theme=None) — Render an open sculptural milestone timeline with native cubic Bezier curves and one focal node.
- format_savings_summary(old_value, new_value, unit='分钟') — Single-source-of-truth formatter for Before -> After savings comparisons.
- render_before_after_chart_takeaway(slide, eyebrow, title, old_label, new_label, old_value, new_value, unit='分钟', series_name='单次更换耗时（分钟）', chart_note=..., takeaway_eyebrow='核心结论 · 示例数据', takeaway_desc=None, takeaway_meta='示例数据 · 与左侧原生图表同源生成', reveal_on_click=True, reveal_dur_ms=480, dark_mode=None, bg_color=None, palette=None, highlight_color=None, title_font=None, body_font=None, latin_font=None, title_size_pt=None, top_offset=0.0, theme=None) — Render a focused 2-value Before/After native chart comparison slide:

## components/deck_theme.py
- **class DeckTheme** — Unified color, typography, and scale tokens shared across a deck.
  - fields: name, dark_mode, bg_primary, bg_secondary, surface, border, text_primary, text_secondary, accent, accent_secondary, chart_palette, title_font, body_font, latin_font, title_size_pt, hero_title_size_pt
- resolve_theme_value(explicit, theme, attr, default) — Resolve parameter precedence: explicit call arg -> theme.<attr> -> component default.
- apply_deck_theme_to_presentation(prs, theme) — Update the primary slide master's native color and font schemes.

## components/editorial_showcase.py
- render_glassmorphism_showcase_slide(slide, *, title, eyebrow='', subtitle='', cards, bg_image_path=None, layout='auto', blur_radius=22.0, tint_alpha_pct=None, border_alpha_pct=None, theme=None) — Render a backdrop-blurred frosted glassmorphism showcase slide.
- render_geometric_collage_slide(slide, *, images, title, eyebrow='', body='', metric_value='', metric_label='', pattern='triangle_x', stroke_color=None, stroke_pt=0.9, theme=None) — Render a modern geometric photo collage slide (`triangle_x` or `hex_cluster`)
- render_magazine_interleave_slide(slide, *, cutout_path, back_text, front_text, eyebrow='', subtitle='', caption='', issue_tag='', canvas_bg=None, block_color=None, grid_color=None, back_text_color=None, front_stroke_color=None, back_size_pt=152.0, front_size_pt=144.0, theme=None) — Build a Swiss-grid magazine cover with true 3-plane depth interleaving:

## components/effects_3d.py
- set_shape_reflection(shape, transparency_pct=48.0, size_pct=27.0, blur_pt=2.0, dist_pt=0.0, dir_deg=90.0, fade_dir_deg=90.0) — Apply native PowerPoint Reflection (<a:reflection>) to a shape or picture.
- set_scene3d_perspective(target_el, rot_x_deg=30.0, rot_y_deg=0.0, rot_z_deg=0.0, fov_deg=85.0, camera_prst='perspectiveFront') — Apply native PowerPoint 3D Rotation (<a:scene3d>) to a shape's spPr OR a group's grpSpPr.

## components/interaction_nav.py
- add_slide_jump_hyperlink(shape, source_slide, target_slide) — Attach a native PowerPoint slide-jump hyperlink (<a:hlinkClick>) to `shape`.
- add_interactive_nav_bar(slide, items, active_index=0, brand_label='', dark_mode=None, accent_color=None, accent_color_2=None, y_pos=0.28, font_name=None, *, theme=None) — Add a sleek, clickable top navigation bar with a Morph-tracked active pill
- render_interactive_toc_slide(slide, items, title='目录导航', eyebrow='CONTENTS', dark_mode=None, bg_color=None, accent_color=None, accent_color_2=None, title_font=None, body_font=None, *, theme=None) — Render an interactive Table of Contents slide where each chapter card is

## components/interactive_courseware.py
- render_quiz_answer_reveal_slide(slide, subject_tag='语文互动课件 · 随堂检测', question='下列诗句中，最能体现「南宋山水画一角半边留白美学」意境的是？', options=..., correct_index=1, explanation=..., accent_color=None, title_font=None, body_font=None, *, theme=None) — Build a 100% native interactive quiz slide using PowerPoint's <p:interactiveSeq>:
- render_hanzi_stroke_order_slide(slide, char='永', pinyin='', meaning='', use_online_data=True, stroke_color='1E1B18', highlight_first_color='B91C1C', grid_color='C2410C', stroke_dur_ms=450, title_font='STXingkai', body_font='STZhongsong') — Render a native vector Chinese Character Stroke-Order Teaching Slide (汉字笔顺):
- render_morph_story_sequence(prs, blank_layout, *, theme=None) — Create a 3-slide Morph shape-transformation + Bezier motion path storytelling demo:

## components/morph_patterns.py
- render_morph_card_expand_pair(overview_slide, detail_slide, *, overview_eyebrow='', overview_title, overview_subtitle='', cards, focus_index=1, detail_eyebrow='', detail_lead='', detail_bullets=(), detail_metric='', detail_metric_label='', detail_specs=(), card_key='MorphFocusCard', title_key='MorphFocusTitle', morph_dur_ms=850, detail_delay_ms=420, morph_manifest=None, src_slide_num=None, dst_slide_num=None, theme=None) — Build a 2-slide Morph card-expansion sequence:
- render_morph_parallax_pair(slide_a, slide_b, *, foreground_image_path, mid_display_text, slide_a_eyebrow='', slide_a_title, slide_a_body='', slide_b_eyebrow='', slide_b_title, slide_b_body='', slide_b_specs=(), bg_image_path=None, morph_dur_ms=950, detail_delay_ms=440, morph_manifest=None, src_slide_num=None, dst_slide_num=None, theme=None) — Build a 2-slide 3-plane cinematic parallax Morph sequence:
- validate_morph_sequence(prs, declared_pairs, strict=True) — Validate Morph pair registration on a Presentation via `validate_morph_pairs`.

## components/multi_photo_layouts.py
- render_crescent_photo_cascade(slide, images, title='步履不停', top_quote=..., body_text=..., accent_dark=None, accent_light=None, bg_tint=None, count=5, title_font=None, body_font=None, *, theme=None) — Render Tutorial Style 1: Sweeping Crescent Gradient Arc + Perspective-Scaled
- render_tilted_mosaic_wall(slide, images, title='绿意无界', subtitle='在广袤天地间，遇见最美的风景', angle_deg=-18.0, bg_from=None, bg_to=None, title_font=None, body_font=None, *, theme=None) — Render Tutorial Style 2: Tilted Stepped Photo Mosaic Wall with clean
- render_perspective_3d_wall(slide, images, title_top='行摄', title_bot='山海', eyebrow='生态保护 · 绿色低碳 · 自然美学', body_text=..., bg_edge=None, bg_mid=None, rows=4, cols=5, rot_x_deg=30.0, fov_deg=85.0, title_font=None, body_font=None, latin_font=None, title_size_pt=None, theme=None) — Render Tutorial Style 3: 3-Stop Linear Background Gradient + Unified Native
- render_radial_donut_gallery(slide, images, hub_title='寻迹\n自然', headline='逃离城市喧嚣\n邂逅山水间的治愈时光', pill_text='跨越山海，感受生命的律动', eyebrow='奔 · 赴 · 山 · 海', tags=..., body_text=..., accent_dark=None, accent_mid=None, segments=4, title_font=None, body_font=None, *, theme=None) — Render Tutorial Style 4: Segmented Radial Donut Ring Photo Gallery (4 annular

## components/process_and_zoom.py
- render_step_reveal_flow(slide, eyebrow, title, steps, subtitle=None, dark_mode=None, bg_color=None, accent_color=None, accent_color_2=None, title_font=None, body_font=None, latin_font=None, title_size_pt=None, theme=None, timeline=None, apply_timeline=True, step_effect='float_in', step_dur_ms=500) — Render a progressive click-by-click process flow slide:
- render_image_morph_zoom_pair(overview_slide, detail_slide, image_path, roi, overview_eyebrow, overview_title, overview_body, callout_title, callout_desc, detail_eyebrow=None, detail_title=None, overview_bullets=None, callout_meta=None, roi_pad=0.3, detail_image_side='left', pointer_target=None, roi_color=None, morph_key='ZoomImage', roi_key='ZoomROI', morph_dur_ms=1100, callout_delay_ms=200, dark_mode=None, bg_color=None, accent_color=None, accent_color_2=None, title_font=None, body_font=None, latin_font=None, title_size_pt=None, theme=None, morph_manifest=None, src_slide_num=None, dst_slide_num=None) — Build a paired Overview -> Detail native PowerPoint Morph zoom sequence:

## components/product_hero_studio.py
- render_baseline_product_cover(slide, image_path, title, subtitle, eyebrow='BEFORE · BASELINE COVER', product_box=(4.82, 0.58, 8.26, 6.17), theme=None) — Render a clean, unembellished baseline product cover for fair before/after comparison.
- render_studio_product_hero(slide, image_path, title, subtitle, eyebrow='AFTER · STUDIO HERO COMPOSITE', product_box=(4.82, 0.58, 8.26, 6.17), focal_point=(0.358, 0.525), focal_ring_diameter=3.72, shadow_y_norm=0.785, accent_color=None, backlight_deep_color='0284C7', backlight_core_color='38BDF8', backlight_strength=1.0, warm_rim_color=None, warm_rim_deep_color='C2410C', rim_edge_x_norm=0.8, rim_edge_y_span=(0.26, 0.74), apply_picture_soft_edge_pt=None, theme=None) — Build an 8-layer editable dark-studio product hero composition around a static product image.

## components/qa_check.py
- strict_failures(report, *, allow_no_editable_text=False)
- audit_pptx(pptx_path, *, min_image_px=400, morph_pairs=())
- qa_arguments(parser)
- morph_manifest(path)

## components/section_dividers.py
- set_slide_background_picture(slide, image_path, slide_w=W, slide_h=H) — Set a slide's native <p:bg><p:bgPr><a:blipFill> picture with aspect-ratio-safe
- set_shape_use_bg_fill(shape) — Apply native PowerPoint Slide Background Fill ('幻灯片背景填充') to a shape:
- set_text_picture_fill(run, slide, image_path) — Fill a text run natively with an image (<a:blipFill> inside <a:rPr>),
- render_giant_number_split_divider(slide, slide_index, image_path, number_text='5', title='“爱大海，\n    爱落日”', subtitle='爱这世间永不褪色的蔚蓝', accent_color=None, left_transparency=0.2, num_transparency=0.2, num_font=None, num_size_pt=980.0, title_font=None, body_font=None, *, theme=None) — Render Tutorial Template 1 (14.jpg–15.jpg): Giant Number Boolean Fragment Divider.
- render_diagonal_cutout_text_divider(slide, slide_index, image_path, cutout_text='PART 5', title='“爱大海，\n    爱落日”', subtitle='爱这世间永不褪色的蔚蓝', accent_color=None, panel_color=None, cutout_font=None, cutout_size_pt=96.0, title_font=None, body_font=None, *, theme=None) — Render Tutorial Template 2 (16.jpg–17.jpg): Diagonal Right-Triangle + Rotated
- render_nested_diamond_window_divider(slide, image_path, chapter_num='05', title='“爱大海，\n    爱落日”', subtitle='爱这世间永不褪色的蔚蓝', accent_color=None, diamond_sizes_in=(2.76, 2.36, 1.97, 1.57), diamond_cx=2.65, diamond_cy=4.05, title_font=None, body_font=None, num_font=None, *, theme=None) — Render Tutorial Template 3 (18.jpg–19.jpg): Concentric 45° Rounded Diamonds
- render_frosted_step_curtain_divider(slide, image_path, chapter_num='05', title='“爱大海，\n    爱落日”', accent_color=None, curtain_color=None, base_width=5.45, step_dx=0.44, corner_r=1.65, transparencies_pct=(0, 25, 50, 75), title_font=None, title_size_pt=None, num_font=None, *, theme=None) — Render Tutorial Template 4 (20.jpg–21.jpg): 4-Layer Stepped Translucent

## components/static_compositions.py
- render_gradient_mask_text_knockout(slide, *, slide_index, image_path, knockout_text, subtitle='', body='', eyebrow='', mask_color=None, mask_box=(0.0, 0.0, 13.333, 7.5), gradient_direction='left_to_right', gradient_angle_deg=None, gradient_stops=None, title_font=None, title_latin_font=None, title_size_pt=82.0, title_box=None, title_align=None, focal_x=0.35, focal_y=0.5, zoom=1.0, theme=None) — Build the editable inputs and return the native text-subtraction operation.
- render_editorial_mask_slide(slide, image_path, title, subtitle, eyebrow='01 · EDITORIAL MASK', footnote='非对称曲线蒙版构图  ·  主体与光轴特征完整保留', mask_style='bezier_sweep_right', mask_box=(4.05, 0.0, 9.283, 7.5), cut_top=0.28, cut_bot=0.02, curve_bulge=0.13, focal_x=0.51, focal_y=0.5, zoom=1.12, place_x=0.62, place_y=0.5, accent_color='0284C7', accent_secondary='38BDF8', theme=None) — Build a high-contrast light editorial slide driven by a bold asymmetric Bezier or
- render_layered_cutout_slide(slide, cutout_path, title, subtitle, eyebrow='02 · LAYERED CUTOUT', frame_watermark='02', ribbon_text=..., frame_box=(6.72, 0.84, 3.92, 5.82), cutout_box=(3.68, 0.24, 9.36, 6.98), accent_color='38BDF8', accent_warm='F59E0B', theme=None) — Build a depth-layered cutout composition where the product silhouette extends boldly
- render_gradient_field_slide(slide, image_path, title, subtitle, eyebrow='03 · GRADIENT & COLOR FIELD', tags=('高帧率稳定采集', '精密 C 接口光学'), photo_box=(2.6, 0.0, 10.733, 7.5), focal_x=0.45, focal_y=0.54, zoom=1.24, place_x=0.62, place_y=0.56, field_top_x=0.48, field_bot_x=0.34, field_colors=('0A2447', '0D4A73', '0E7490'), accent_color='38BDF8', theme=None) — Build a cinematic gradient-and-shape composition:

## scripts/ooxml_visual_kit.py
- set_gradient_fill(shape, stops, angle_deg=0.0) — Apply a native multi-stop DrawingML linear gradient fill (with per-stop alpha) to any shape.
- set_radial_gradient_fill(shape, stops, center_x=0.5, center_y=0.5) — Apply a native multi-stop DrawingML radial gradient fill (<a:path path='circle'>) to any shape.
- set_shape_alpha(shape, alpha_pct)
- set_line_style(shape, color=None, width_pt=1.0, alpha_pct=100.0, dashed=None, grad_stops=None, grad_angle=0.0) — Set solid or gradient stroke on a shape's <a:ln>.
- set_shape_shadow(shape, blur_pt=10.0, dist_pt=4.0, angle_deg=90.0, color='0E0B09', alpha_pct=35.0) — Add or update <a:outerShdw> on a shape without clobbering sibling effects (e.g. softEdge, glow, refl
- set_soft_edge(shape, radius_pt=18.0) — Apply native DrawingML <a:softEdge> feathering while preserving sibling effects (e.g. outerShdw).
- add_radial_glow(slide, cx, cy, diameter, core_hex, edge_hex=None, alpha_core=42.0, soft_edge_pt=18.0, name='RadialGlow') — Add a seamless, borderless volumetric light halo using native radial gradient + softEdge.
- add_gradient_scrim(slide, x, y, w, h, stops, angle_deg=90.0) — Add a borderless native translucent gradient scrim for smooth visual blending.
- add_bezier_shape(slide, x, y, w, h, commands, closed=True, fill=None, fill_alpha=100.0, grad_stops=None, grad_angle=0.0, stroke=None, stroke_pt=1.5, stroke_alpha=100.0, stroke_grad=None, shadow=None, name='BezierShape') — Create a 100% native editable PowerPoint cubic Bezier freeform shape.
- compute_focal_crop(img_w, img_h, box_w, box_h, focal_x=0.5, focal_y=0.5, zoom=1.0, place_x=0.5, place_y=0.5) — Compute exact aspect-ratio-preserving crop fractions (cL, cT, cR, cB) in [0..1]
- add_picture_cover(slide, img_path, x, y, w, h, focal_x=0.5, focal_y=0.5, zoom=1.0, place_x=0.5, place_y=0.5, name='CoverPicture') — Insert a native replaceable PowerPoint picture filling (x, y, w, h) with focal-point crop.
- place_shape_zorder(shape, anchor, position='behind') — Move `shape` immediately 'behind' or 'in_front' of `anchor` in the slide's z-order tree.
- add_bezier_picture(slide, img_path, x, y, w, h, commands, stroke=None, stroke_pt=0.0, stroke_alpha=100.0, focal_x=0.5, focal_y=0.5, zoom=1.0, place_x=0.5, place_y=0.5, shadow=None, name='BezierPicture') — Create a 100% native PowerPoint cubic Bezier shape filled with an unstretched photo
- polygon_commands(sides=3, rotation_deg=0.0, vertices=None) — Return a closed M/L path in the unit box. Regular polygons start at the top.
- fade_image_alpha(src_path, out_path, direction='left', start_pct=0.0, end_pct=38.0) — Multiply the original alpha by an edge-to-interior smoothstep mask.
- add_glass_card(slide, x, y, w, h, *, bg_image_path=None, slide_w=13.333, slide_h=7.5, blur_radius=18.0, tint_hex='FFFFFF', tint_alpha_pct=22.0, border_hex='FFFFFF', border_alpha_pct=55.0, border_pt=1.0, corner_radius=0.08, shadow=True, noise_strength=4, name='GlassCard') — Add one native rounded glass container. Blur and noise are measured in image pixels.
- add_editorial_grid(slide, *, cols=12, rows=6, margin_x=0.55, margin_y=0.45, color='FFFFFF', alpha_pct=12.0, width_pt=0.5, name_prefix='EditorialGrid') — Draw editable guide lines at each row and column boundary.
- add_environment_lighting(slide, mode='diagonal_sunlight', *, light_angle_deg=32.0, direction='top_right', shadow_color='0A0708', shadow_opacity_pct=72.0, soft_edge_pt=28.0, beam_width_ratio=0.34, beam_center_x=0.44, beam_center_y=0.5, ambient_falloff=True, ambient_opacity_pct=55.0, ambient_angle_deg=None, light_color='FFF4DC', light_opacity_pct=12.0, secondary_light_color='F97316', secondary_light_opacity_pct=32.0, window_cols=2, window_rows=2, window_mullion_in=0.32, slide_w=13.333, slide_h=7.5, name_prefix='BgEnvLight') — Add editable lighting layers in back-to-front order.
- wave_band_commands(top_y0=0.22, top_y1=0.06, top_y2=0.34, top_y3=0.14, bot_y0=0.82, bot_y1=0.68, bot_y2=0.96, bot_y3=0.76) — Dual S-curve horizontal wave band (ideal for landscape photo masks & ribbons).
- single_wave_curve_commands(y0=0.22, cy1=0.06, cy2=0.34, y3=0.14) — Open single smooth cubic Bezier curve (for offset gold/accent strokes).
- editorial_mask_commands(style='bezier_sweep_right', cut_top=0.28, cut_bot=0.02, curve_bulge=0.1) — Generate normalized [0..1] (closed_mask_commands, open_edge_accent_commands) for
- diagonal_fluid_commands(left_top=0.16, right_top=0.0, right_bot=0.82, left_bot=1.0) — Sweeping modern diagonal fluid Bezier band (ideal for tech/product slides).
- organic_blob_commands(seed=7, wobble=0.11, n_pts=8) — Smooth closed organic Bezier blob (Catmull-Rom -> cubic Bezier conversion).
- smooth_area_wave_commands(values) — Convert normalized [0..1] data series into a smooth cubic Bezier area silhouette.
- check_font_coverage(text, font_name) — Return list of non-whitespace characters in `text` missing from `font_name`.
- resolve_safe_cjk_font(text, preferred_font, category='serif_heavy') — Check if `preferred_font` covers every glyph in `text`.
- style_run(run, ea_font='STZhongsong', latin_font=None, size_pt=20.0, color='24201C', text_alpha_pct=100.0, bold=False, italic=False, tracking_pt=0.0, grad_stops=None, grad_angle=90.0, stroke_color=None, stroke_pt=0.0, stroke_alpha=100.0, hollow=False, shadow=None, glow=None, auto_fallback=True, fallback_category='serif_heavy') — Apply full native DrawingML text effects to a python-pptx Run:
- add_styled_textbox(slide, x, y, w, h, paragraphs, align=PP_ALIGN.LEFT, line_spacing=1.32, space_before_pt=0.0, space_after_pt=0.0, rotation=0.0, name='StyledText') — Add a zero-margin editable textbox with rich native DrawingML typography.
- measure_text_box(paragraphs, w, h=None, line_spacing=1.32, space_before_pt=0.0, space_after_pt=0.0, margin_h_in=0.0, margin_v_in=0.0) — Estimate wrapped line count, required box height (inches), and overflow status for the
- auto_cutout_foreground(src_path, out_path, mode='grabcut', rect_margin=0.06, feather_px=1.5, bg_tolerance=34, keep_largest_n=0, remove_interior_bg=False) — Automatically remove background and export a clean transparent RGBA PNG.
- make_texture_bg(out_path, style='paper', base_hex='F2E8D5', size=(1920, 1080), seed=42) — Generate subtle tactile background textures (paper, dark_slate, alabaster).
- add_picture_fit(slide, img_path, box_x, box_y, box_w, box_h, anchor_x=0.5, anchor_y=0.5) — Insert image strictly preserving native aspect ratio inside (box_x, box_y, box_w, box_h).

## scripts/ooxml_motion_kit.py
- tag_morph_pair(shape, key) — Tag shapes across consecutive slides with identical '!!<key>' names so
- validate_morph_pairs(prs, declared_pairs, strict=True) — Validate author-declared Morph pairs on a Presentation before saving/exporting.
- **class MorphManifest** — Convenience collector to declare Morph pairs while building slides and validate before save.
  - .__init__()
  - .declare(src_slide_num, dst_slide_num, key)
  - .validate(prs, strict=True)
- set_slide_transition(slide, kind='fade', duration_ms=700, direction='l', morph_option='byObject', advance_after_ms=None) — Attach a native PowerPoint slide transition to `slide`.
- **class SlideTimeline** — Builds a clean, native PowerPoint MainSequence <p:timing> tree for one slide.
  - .__init__(slide)
  - .add(shape, effect='fade_in', trigger='on_click', dur_ms=600, delay_ms=0, direction='bottom', scale_pct=112.0, auto_reverse=True, path_str=None, para_idx=None, *, repeat_count=None, accel_pct=None, decel_pct=None, to_alpha_pct=35.0, to_color='38BDF8', target_attr='fillcolor')
  - .animate_by_paragraph(textbox_shape, effect='fade_in', first_trigger='on_click', subsequent_trigger='after_previous', dur_ms=480, stagger_delay_ms=120, direction='up')
  - .add_trigger(trigger_shape, target_shape, effect='fade_in', trigger='on_click', dur_ms=500, delay_ms=0, direction='bottom', scale_pct=112.0, auto_reverse=True, path_str=None, para_idx=None, *, repeat_count=None, accel_pct=None, decel_pct=None, to_alpha_pct=35.0, to_color='38BDF8', target_attr='fillcolor')
  - .animate_chart(chart_shape, by='category', effect='fade_in', first_trigger='on_click', subsequent_trigger='after_previous', dur_ms=450, stagger_delay_ms=120, direction='up')
  - .add_group_reveal(shapes, effect='float_in', stagger_ms=120, dur_ms=450, direction='up', start_trigger='with_previous')
  - .apply()

## Theme Presets (components.deck_theme)
- KEYNOTE_OBSIDIAN, EXECUTIVE_SLATE_LIGHT, CULTURAL_XUAN_WARM, ACADEMIC_MINIMAL — or instantiate custom DeckTheme(...) per domain/client.
