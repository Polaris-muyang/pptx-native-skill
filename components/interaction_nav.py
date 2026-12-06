"""
interaction_nav.py — Native Interactive Navigation & Click-Jump Components
==========================================================================
100% pure OOXML interactive slide navigation (zero VBA / zero macros):
  - add_slide_jump_hyperlink()   : Native <a:hlinkClick action="ppaction://hlinksldjump"/>
  - add_interactive_nav_bar()    : Top/bottom persistent nav bar with !!NavIndicator Morph pill
  - render_interactive_toc_slide(): Clickable visual chapter index slide

Works natively in Microsoft PowerPoint (2016+/365) and WPS Presentation.
"""

import sys
from pathlib import Path
from typing import Dict, List, Optional, Sequence

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Inches

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from ooxml_visual_kit import (  # noqa: E402
    add_gradient_scrim,
    add_styled_textbox,
    set_gradient_fill,
    set_line_style,
    set_shape_shadow,
)
if __package__:
    from .deck_theme import DeckTheme, resolve_theme_value
else:
    from deck_theme import DeckTheme, resolve_theme_value


W = 13.333
H = 7.5
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _set_solid_fill(shape, hex_color: str, alpha_pct: int = 100) -> None:
    spPr = shape._element.spPr
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        ex = spPr.find(f"{{{A_NS}}}{tag}")
        if ex is not None:
            spPr.remove(ex)
    sf = etree.Element(f"{{{A_NS}}}solidFill")
    srgb = etree.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_color.lstrip("#").upper())
    if alpha_pct < 100:
        etree.SubElement(srgb, f"{{{A_NS}}}alpha", val=str(int(round(alpha_pct * 1000))))
    insert_idx = len(spPr)
    for idx, ch in enumerate(spPr):
        if ch.tag in (f"{{{A_NS}}}ln", f"{{{A_NS}}}effectLst", f"{{{A_NS}}}scene3d", f"{{{A_NS}}}extLst"):
            insert_idx = idx
            break
    spPr.insert(insert_idx, sf)


def add_slide_jump_hyperlink(shape, source_slide, target_slide) -> None:
    """
    Attach a native PowerPoint slide-jump hyperlink (<a:hlinkClick>) to `shape`.
    Clicking the shape during Slide Show jumps directly to `target_slide`.
    """
    if target_slide is None:
        return
    rId = source_slide.part.relate_to(target_slide.part, RT.SLIDE)
    cNvPr = shape._element.nvSpPr.cNvPr
    for ex in cNvPr.findall(f"{{{A_NS}}}hlinkClick"):
        cNvPr.remove(ex)
    hl = etree.Element(
        f"{{{A_NS}}}hlinkClick",
        {
            f"{{{R_NS}}}id": rId,
            "action": "ppaction://hlinksldjump",
        },
    )
    # In CT_NonVisualDrawingProps, hlinkClick comes before hlinkHover and extLst
    insert_idx = 0
    for idx, ch in enumerate(cNvPr):
        if ch.tag in (f"{{{A_NS}}}hlinkHover", f"{{{A_NS}}}extLst"):
            insert_idx = idx
            break
        insert_idx = idx + 1
    cNvPr.insert(insert_idx, hl)


def add_interactive_nav_bar(
    slide,
    items: Sequence[Dict],
    active_index: int = 0,
    brand_label: str = "",
    dark_mode: Optional[bool] = None,
    accent_color: Optional[str] = None,
    accent_color_2: Optional[str] = None,
    y_pos: float = 0.28,
    font_name: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
) -> None:
    """
    Add a sleek, clickable top navigation bar with a Morph-tracked active pill
    (`name="!!NavIndicator"`). Each item dict: `{"label": str, "target_slide": slide_or_None}`.
    When slides use Morph transition, clicking any tab glides `!!NavIndicator` smoothly.
    """
    dark_mode = resolve_theme_value(dark_mode, theme, "dark_mode", False)
    accent_color = resolve_theme_value(accent_color, theme, "accent", "2563EB")
    accent2 = resolve_theme_value(accent_color_2 or None, theme, "accent_secondary", accent_color)
    font_name = resolve_theme_value(font_name, theme, "body_font", "Microsoft YaHei")
    latin_font = resolve_theme_value(None, theme, "latin_font", "Segoe UI")
    text_muted = resolve_theme_value(None, theme, "text_secondary", "94A3B8" if dark_mode else "64748B")
    bar_bg = resolve_theme_value(None, theme, "bg_secondary", "111827" if dark_mode else "F1F5F9")
    bar_border = resolve_theme_value(None, theme, "border", "1E293B" if dark_mode else "E2E8F0")
    brand_color = resolve_theme_value(None, theme, "text_primary", "E2E8F0" if dark_mode else "1E293B")
    text_active = "FFFFFF"

    if brand_label:
        add_styled_textbox(
            slide, 0.55, y_pos + 0.04, 3.20, 0.36,
            [[{"text": brand_label, "ea_font": font_name, "latin_font": latin_font,
               "size_pt": 11.5, "bold": True,
               "color": brand_color, "tracking_pt": 1.2}]],
            align=PP_ALIGN.LEFT, name="NavBrandLabel",
        )

    n = len(items)
    if n == 0:
        return
    item_w = min(1.55, 7.60 / max(1, n))
    pill_h = 0.36
    total_w = item_w * n + 0.16
    start_x = W - 0.55 - total_w

    # Track capsule behind all nav items
    track = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(start_x), Inches(y_pos), Inches(total_w), Inches(pill_h + 0.08),
    )
    track.name = "!!NavTrack"
    track.adjustments[0] = 0.5
    _set_solid_fill(track, bar_bg, alpha_pct=88 if dark_mode else 95)
    set_line_style(track, bar_border, width_pt=0.75)
    track.shadow.inherit = False

    # Morph-tracked active highlight pill
    act_idx = max(0, min(n - 1, active_index))
    act_x = start_x + 0.08 + act_idx * item_w
    ind = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(act_x), Inches(y_pos + 0.04), Inches(item_w), Inches(pill_h),
    )
    ind.name = "!!NavIndicator"
    ind.adjustments[0] = 0.5
    set_gradient_fill(ind, [(0, accent_color, 100), (100, accent2, 100)], angle_deg=0)
    set_line_style(ind, None)
    ind.shadow.inherit = False

    # Clickable tab labels (each wired with native slide-jump hyperlink)
    for idx, item in enumerate(items):
        ix = start_x + 0.08 + idx * item_w
        is_act = idx == act_idx
        tb = add_styled_textbox(
            slide, ix, y_pos + 0.06, item_w, pill_h - 0.02,
            [[{"text": str(item["label"]), "ea_font": font_name, "latin_font": latin_font,
               "size_pt": 10.5, "bold": is_act,
               "color": text_active if is_act else text_muted}]],
            align=PP_ALIGN.CENTER, name=f"NavTab_{idx + 1}",
        )
        target = item.get("target_slide")
        if target is not None and not is_act:
            add_slide_jump_hyperlink(tb, slide, target)


def render_interactive_toc_slide(
    slide,
    items: Sequence[Dict],
    title: str = "目录导航",
    eyebrow: str = "CONTENTS",
    dark_mode: Optional[bool] = None,
    bg_color: Optional[str] = None,
    accent_color: Optional[str] = None,
    accent_color_2: Optional[str] = None,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    *,
    theme: Optional[DeckTheme] = None,
) -> None:
    """
    Render an interactive Table of Contents slide where each chapter card is
    wired with a native PowerPoint click-to-jump hyperlink (`ppaction://hlinksldjump`).
    Each item dict: `{"num": "01", "title": str, "desc": str, "target_slide": slide_or_None}`.
    """
    dark_mode = resolve_theme_value(dark_mode, theme, "dark_mode", False)
    accent_color = resolve_theme_value(accent_color, theme, "accent", "2563EB")
    accent2 = resolve_theme_value(accent_color_2 or None, theme, "accent_secondary", accent_color)
    title_font = resolve_theme_value(title_font, theme, "title_font", "Microsoft YaHei")
    body_font = resolve_theme_value(body_font, theme, "body_font", "Microsoft YaHei")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    label_font = resolve_theme_value(None, theme, "latin_font", "Segoe UI")
    title_size = resolve_theme_value(None, theme, "title_size_pt", 36.0)
    bg1 = resolve_theme_value(bg_color or None, theme, "bg_primary", "0B1120" if dark_mode else "F8FAFC")
    bg2 = resolve_theme_value(None, theme, "bg_secondary", "111C33" if dark_mode else "EFF6FF")
    card_bg = resolve_theme_value(None, theme, "surface", "152038" if dark_mode else "FFFFFF")
    card_border = resolve_theme_value(None, theme, "border", "243554" if dark_mode else "E2E8F0")
    fg_main = resolve_theme_value(None, theme, "text_primary", "F8FAFC" if dark_mode else "0F172A")
    fg_sub = resolve_theme_value(None, theme, "text_secondary", "94A3B8" if dark_mode else "64748B")

    add_gradient_scrim(slide, 0.0, 0.0, W, H, stops=[(0, bg1, 100), (100, bg2, 100)], angle_deg=135)

    # Header
    add_styled_textbox(
        slide, 0.75, 0.70, 5.00, 0.35,
        [[{"text": eyebrow, "latin_font": label_font, "ea_font": body_font,
           "size_pt": 11, "bold": True, "color": accent_color, "tracking_pt": 3.0}]],
        name="TocEyebrow",
    )
    add_styled_textbox(
        slide, 0.75, 1.05, 8.00, 0.75,
        [[{"text": title, "ea_font": title_font, "latin_font": latin_font, "size_pt": title_size, "bold": True, "color": fg_main}]],
        name="TocTitle",
    )
    add_styled_textbox(
        slide, 8.20, 1.25, 4.40, 0.40,
        [[{"text": "放映模式下点击任意章节卡片即可直达对应页面", "ea_font": body_font, "latin_font": latin_font,
           "size_pt": 10.5, "color": fg_sub}]],
        align=PP_ALIGN.RIGHT, name="TocHint",
    )

    # 2x2 or 1xN responsive card grid
    n = len(items)
    cols = 2 if n >= 4 else max(1, n)
    rows = (n + cols - 1) // cols
    margin_x = 0.75
    gap_x = 0.38
    gap_y = 0.38
    start_y = 2.15
    usable_w = W - 2 * margin_x
    usable_h = H - start_y - 0.75
    cw = (usable_w - gap_x * (cols - 1)) / cols
    ch = min(2.20, (usable_h - gap_y * (rows - 1)) / rows)

    for idx, it in enumerate(items):
        r = idx // cols
        c = idx % cols
        cx = margin_x + c * (cw + gap_x)
        cy = start_y + r * (ch + gap_y)

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(ch)
        )
        card.name = f"TocCard_{idx + 1}"
        card.adjustments[0] = 0.08
        _set_solid_fill(card, card_bg, alpha_pct=96)
        set_line_style(card, card_border, width_pt=1.0)
        set_shape_shadow(card, blur_pt=14, dist_pt=4, angle_deg=90,
                         color="020617" if dark_mode else "94A3B8", alpha_pct=22 if dark_mode else 16)

        # Left accent pill stripe inside card
        stripe = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx + 0.22), Inches(cy + 0.32), Inches(0.08), Inches(ch - 0.64)
        )
        stripe.name = f"TocStripe_{idx + 1}"
        stripe.adjustments[0] = 0.5
        set_gradient_fill(stripe, [(0, accent_color, 100), (100, accent2, 100)], angle_deg=90)
        set_line_style(stripe, None)
        stripe.shadow.inherit = False

        # Number + Title + Description
        num_str = str(it.get("num", f"0{idx + 1}"))
        add_styled_textbox(
            slide, cx + 0.48, cy + 0.26, 1.35, 0.65,
            [[{"text": num_str, "latin_font": label_font, "ea_font": title_font,
               "size_pt": 32, "bold": True,
               "grad_stops": [(0, accent_color, 100), (100, accent2, 100)], "grad_angle": 0}]],
            name=f"TocNum_{idx + 1}",
        )
        add_styled_textbox(
            slide, cx + 0.48, cy + 0.94, cw - 0.80, 0.48,
            [[{"text": str(it.get("title", "")), "ea_font": title_font, "latin_font": latin_font,
               "size_pt": 18, "bold": True, "color": fg_main}]],
            name=f"TocItemTitle_{idx + 1}",
        )
        if it.get("desc"):
            add_styled_textbox(
                slide, cx + 0.48, cy + 1.44, cw - 0.80, 0.58,
                [[{"text": str(it["desc"]), "ea_font": body_font, "latin_font": latin_font,
                   "size_pt": 12, "color": fg_sub}]],
                line_spacing=1.35, name=f"TocItemDesc_{idx + 1}",
            )

        # Transparent clickable hotspot covering the whole card so clicking anywhere jumps!
        target = it.get("target_slide")
        if target is not None:
            hit = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(ch)
            )
            hit.name = f"TocHitbox_{idx + 1}"
            hit.adjustments[0] = 0.08
            _set_solid_fill(hit, "FFFFFF", alpha_pct=0)
            set_line_style(hit, None)
            hit.shadow.inherit = False
            add_slide_jump_hyperlink(hit, slide, target)
