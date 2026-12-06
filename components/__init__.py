"""Reusable native PowerPoint design & animation component library."""

from .animation_choreographer import auto_choreograph_slide
from .business_layouts import (
    render_closing_summary_slide,
    render_comparison_columns_slide,
    render_native_table_slide,
)
from .com_boolean_ops import apply_boolean_ops
from .data_viz_layouts import (
    format_savings_summary,
    render_before_after_chart_takeaway,
    render_bento_kpi_grid,
    render_executive_chart_insight,
    render_milestone_timeline,
)
from .deck_theme import (
    ACADEMIC_MINIMAL,
    CULTURAL_XUAN_WARM,
    EXECUTIVE_SLATE_LIGHT,
    KEYNOTE_OBSIDIAN,
    DeckTheme,
    apply_deck_theme_to_presentation,
    resolve_theme_value,
)
from .editorial_showcase import (
    render_geometric_collage_slide,
    render_glassmorphism_showcase_slide,
    render_magazine_interleave_slide,
)
from .morph_patterns import (
    render_morph_card_expand_pair,
    render_morph_parallax_pair,
    validate_morph_sequence,
)
from .effects_3d import set_scene3d_perspective, set_shape_reflection
from .interaction_nav import (
    add_interactive_nav_bar,
    add_slide_jump_hyperlink,
    render_interactive_toc_slide,
)
from .interactive_courseware import (
    render_hanzi_stroke_order_slide,
    render_morph_story_sequence,
    render_quiz_answer_reveal_slide,
)
from .multi_photo_layouts import (
    render_crescent_photo_cascade,
    render_perspective_3d_wall,
    render_radial_donut_gallery,
    render_tilted_mosaic_wall,
)
from .process_and_zoom import (
    render_image_morph_zoom_pair,
    render_step_reveal_flow,
)
from .product_hero_studio import (
    render_baseline_product_cover,
    render_studio_product_hero,
)
from .static_compositions import (
    render_editorial_mask_slide,
    render_gradient_field_slide,
    render_gradient_mask_text_knockout,
    render_layered_cutout_slide,
)
from .section_dividers import (
    render_diagonal_cutout_text_divider,
    render_frosted_step_curtain_divider,
    render_giant_number_split_divider,
    render_nested_diamond_window_divider,
    set_shape_use_bg_fill,
    set_slide_background_picture,
    set_text_picture_fill,
)
from .verify_animations_com import audit_animations_in_powerpoint

__all__ = [
    # Theme system
    "DeckTheme",
    "KEYNOTE_OBSIDIAN",
    "EXECUTIVE_SLATE_LIGHT",
    "CULTURAL_XUAN_WARM",
    "ACADEMIC_MINIMAL",
    "apply_deck_theme_to_presentation",
    "resolve_theme_value",
    # Atomic effects, fills & boolean helpers
    "set_shape_reflection",
    "set_scene3d_perspective",
    "set_slide_background_picture",
    "set_shape_use_bg_fill",
    "set_text_picture_fill",
    "apply_boolean_ops",
    # Interaction, courseware & animation orchestration
    "add_slide_jump_hyperlink",
    "add_interactive_nav_bar",
    "render_interactive_toc_slide",
    "render_quiz_answer_reveal_slide",
    "render_hanzi_stroke_order_slide",
    "render_morph_story_sequence",
    "auto_choreograph_slide",
    "audit_animations_in_powerpoint",
    # Data visualization & Bento layouts
    "format_savings_summary",
    "render_before_after_chart_takeaway",
    "render_bento_kpi_grid",
    "render_executive_chart_insight",
    "render_milestone_timeline",
    "render_native_table_slide",
    "render_comparison_columns_slide",
    "render_closing_summary_slide",
    # Progressive flow, Morph zoom, Studio Hero & Static Image Compositions
    "render_step_reveal_flow",
    "render_image_morph_zoom_pair",
    "render_baseline_product_cover",
    "render_studio_product_hero",
    "render_editorial_mask_slide",
    "render_layered_cutout_slide",
    "render_gradient_field_slide",
    "render_gradient_mask_text_knockout",
    # Multi-photo layouts
    "render_crescent_photo_cascade",
    "render_tilted_mosaic_wall",
    "render_perspective_3d_wall",
    "render_radial_donut_gallery",
    # Static editorial showcase & Morph storytelling patterns
    "render_glassmorphism_showcase_slide",
    "render_geometric_collage_slide",
    "render_magazine_interleave_slide",
    "render_morph_card_expand_pair",
    "render_morph_parallax_pair",
    "validate_morph_sequence",
    # Section dividers
    "render_giant_number_split_divider",
    "render_diagonal_cutout_text_divider",
    "render_nested_diamond_window_divider",
    "render_frosted_step_curtain_divider",
]
