"""
data_viz_layouts.py — Reusable Native Data Visualization & Asymmetric Bento Components
======================================================================================
Distilled from top Business Pitch, AI Tech Keynote, and Morph Timeline decks:
  1. render_bento_kpi_grid          — Asymmetric Bento modular KPI & highlight grid (dark/light)
  2. render_executive_chart_insight — Native editable PowerPoint <c:chart> + 3 executive insights
  3. render_milestone_timeline      — Open milestones on a hairline horizontal timeline

All text, shapes, and charts are 100% PowerPoint-native and independently editable.
"""

import math
import sys
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from ooxml_motion_kit import SlideTimeline  # noqa: E402
from ooxml_visual_kit import (  # noqa: E402
    add_bezier_shape,
    add_gradient_scrim,
    add_styled_textbox,
    measure_text_box,
    set_gradient_fill,
    set_line_style,
    set_shape_shadow,
)

W = 13.333
H = 7.5
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def _rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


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


from .deck_theme import DeckTheme, resolve_theme_value

# ---------------------------------------------------------------------------
# 1. Asymmetric Bento KPI & Feature Grid (AI / Tech / Business Executive)
# ---------------------------------------------------------------------------

def render_bento_kpi_grid(
    slide,
    eyebrow: str,
    title: str,
    hero_card: Dict,
    sub_cards: Sequence[Dict],
    dark_mode: Optional[bool] = None,
    bg_color: Optional[str] = None,
    accent_color: Optional[str] = None,
    accent_color_2: Optional[str] = None,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    latin_font: Optional[str] = None,
    title_size_pt: Optional[float] = None,
    top_offset: float = 0.0,
    theme: Optional[DeckTheme] = None,
) -> None:
    """
    Render an asymmetric Bento Grid slide:
      - Left tall Hero KPI card (42% width) with native gradient display metric
      - Right 3-card asymmetric cluster (1 wide top card + 2 bottom cards)
    Precedence: explicit arg -> theme -> legacy component default.
    """
    _dark = resolve_theme_value(dark_mode, theme, "dark_mode", True)
    _accent = resolve_theme_value(accent_color, theme, "accent", "38BDF8")
    _accent2 = resolve_theme_value(accent_color_2, theme, "accent_secondary", "818CF8")
    _title_font = resolve_theme_value(title_font, theme, "title_font", "Microsoft YaHei")
    _body_font = resolve_theme_value(body_font, theme, "body_font", "Microsoft YaHei")
    _latin_font = resolve_theme_value(latin_font, theme, "latin_font", "Segoe UI")
    _title_size = resolve_theme_value(title_size_pt, theme, "title_size_pt", 28.0)

    bg1 = resolve_theme_value(bg_color, theme, "bg_primary", "090E1A" if _dark else "F8FAFC")
    bg2 = theme.bg_secondary if theme is not None else ("111A2E" if _dark else "EEF2F8")
    card_bg = theme.surface if theme is not None else ("131D33" if _dark else "FFFFFF")
    card_border = theme.border if theme is not None else ("233457" if _dark else "E2E8F0")
    fg_main = theme.text_primary if theme is not None else ("F8FAFC" if _dark else "0F172A")
    fg_sub = theme.text_secondary if theme is not None else ("94A3B8" if _dark else "475569")
    dark_mode, accent_color, accent_color_2 = _dark, _accent, _accent2
    title_font, body_font = _title_font, _body_font

    add_gradient_scrim(slide, 0.0, 0.0, W, H, stops=[(0, bg1, 100), (100, bg2, 100)], angle_deg=135)

    # Slide Header (conclusion-first headline)
    y0 = 0.58 + top_offset
    add_styled_textbox(
        slide, 0.70, y0, 6.00, 0.30,
        [[{"text": eyebrow, "latin_font": _latin_font, "ea_font": body_font,
           "size_pt": 10.5, "bold": True, "color": accent_color, "tracking_pt": 2.6}]],
        name="BentoEyebrow",
    )
    add_styled_textbox(
        slide, 0.70, y0 + 0.30, 11.90, 0.68,
        [[{"text": title, "ea_font": title_font, "latin_font": _latin_font,
           "size_pt": _title_size, "bold": True, "color": fg_main}]],
        name="BentoTitle",
    )

    grid_y = y0 + 1.15
    grid_h = H - grid_y - 0.55
    gap = 0.28
    left_w = 5.05
    right_x = 0.70 + left_w + gap
    right_w = W - 0.70 - right_x

    # --- Left Hero KPI Card ---
    hero = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.70), Inches(grid_y), Inches(left_w), Inches(grid_h)
    )
    hero.name = "BentoHeroCard"
    hero.adjustments[0] = 0.06
    _set_solid_fill(hero, card_bg, alpha_pct=96)
    set_line_style(hero, color=None, width_pt=1.5, grad_stops=[(0, accent_color, 90), (100, accent_color_2, 85)], grad_angle=135)
    set_shape_shadow(hero, blur_pt=18, dist_pt=6, angle_deg=90,
                     color="020617" if dark_mode else "64748B", alpha_pct=35 if dark_mode else 16)

    if hero_card.get("tag"):
        add_styled_textbox(
            slide, 1.05, grid_y + 0.38, left_w - 0.70, 0.34,
            [[{"text": str(hero_card["tag"]), "ea_font": body_font, "latin_font": _latin_font,
               "size_pt": 11.5, "bold": True, "color": accent_color, "tracking_pt": 1.4}]],
            name="BentoHeroTag",
        )

    # Native text-gradient big metric! (sized cleanly so metric + short unit never wrap onto headline)
    metric_runs = [
        {"text": str(hero_card.get("metric", "")), "latin_font": _latin_font, "ea_font": title_font,
         "size_pt": 56, "bold": True,
         "grad_stops": [(0, accent_color, 100), (100, accent_color_2, 100)], "grad_angle": 0}
    ]
    if hero_card.get("unit"):
        metric_runs.append(
            {"text": " " + str(hero_card["unit"]), "latin_font": _latin_font, "ea_font": body_font,
             "size_pt": 15.5, "bold": True, "color": fg_sub}
        )
    add_styled_textbox(slide, 1.05, grid_y + 0.82, left_w - 0.65, 1.18, [metric_runs], name="BentoHeroMetric")

    add_styled_textbox(
        slide, 1.05, grid_y + 2.16, left_w - 0.70, 0.88,
        [[{"text": str(hero_card.get("headline", "")), "ea_font": title_font, "latin_font": _latin_font,
           "size_pt": 17.5, "bold": True, "color": fg_main}]],
        line_spacing=1.30, name="BentoHeroHeadline",
    )
    add_styled_textbox(
        slide, 1.05, grid_y + 3.12, left_w - 0.70, max(1.10, grid_h - 3.35),
        [[{"text": str(hero_card.get("desc", "")), "ea_font": body_font, "latin_font": _latin_font,
           "size_pt": 12.5, "color": fg_sub}]],
        line_spacing=1.48, name="BentoHeroDesc",
    )

    # --- Right Asymmetric Cluster: 1 Wide Top Card + 2 Bottom Cards ---
    top_h = grid_h * 0.45
    bot_y = grid_y + top_h + gap
    bot_h = grid_h - top_h - gap
    half_w = (right_w - gap) / 2.0

    rects = [
        (right_x, grid_y, right_w, top_h),
        (right_x, bot_y, half_w, bot_h),
        (right_x + half_w + gap, bot_y, half_w, bot_h),
    ]

    for idx, (rx, ry, rw, rh) in enumerate(rects):
        if idx >= len(sub_cards):
            break
        sc = sub_cards[idx]
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(ry), Inches(rw), Inches(rh)
        )
        box.name = f"BentoSubCard_{idx + 1}"
        box.adjustments[0] = 0.08
        _set_solid_fill(box, card_bg, alpha_pct=94)
        set_line_style(box, card_border, width_pt=1.0)
        set_shape_shadow(box, blur_pt=12, dist_pt=4, angle_deg=90,
                         color="020617" if dark_mode else "94A3B8", alpha_pct=25 if dark_mode else 14)

        if idx == 0:
            # Wide top card: left metric + right title/desc
            add_styled_textbox(
                slide, rx + 0.35, ry + 0.42, 2.35, 1.25,
                [[{"text": str(sc.get("metric", "")), "latin_font": _latin_font, "ea_font": title_font,
                   "size_pt": 44, "bold": True,
                   "grad_stops": [(0, accent_color, 100), (100, accent_color_2, 100)], "grad_angle": 0}]],
                name=f"BentoSubMetric_{idx + 1}",
            )
            add_styled_textbox(
                slide, rx + 2.78, ry + 0.36, rw - 3.10, 0.48,
                [[{"text": str(sc.get("title", "")), "ea_font": title_font, "latin_font": _latin_font,
                   "size_pt": 17, "bold": True, "color": fg_main}]],
                name=f"BentoSubTitle_{idx + 1}",
            )
            add_styled_textbox(
                slide, rx + 2.78, ry + 0.88, rw - 3.10, rh - 1.10,
                [[{"text": str(sc.get("desc", "")), "ea_font": body_font, "latin_font": _latin_font,
                   "size_pt": 12.5, "color": fg_sub}]],
                line_spacing=1.45, name=f"BentoSubDesc_{idx + 1}",
            )
        else:
            # Compact bottom cards: stacked metric -> title -> desc
            add_styled_textbox(
                slide, rx + 0.30, ry + 0.26, rw - 0.60, 0.78,
                [[{"text": str(sc.get("metric", "")), "latin_font": _latin_font, "ea_font": title_font,
                   "size_pt": 34, "bold": True,
                   "grad_stops": [(0, accent_color, 100), (100, accent_color_2, 100)], "grad_angle": 0}]],
                name=f"BentoSubMetric_{idx + 1}",
            )
            add_styled_textbox(
                slide, rx + 0.30, ry + 1.08, rw - 0.60, 0.42,
                [[{"text": str(sc.get("title", "")), "ea_font": title_font, "latin_font": _latin_font,
                   "size_pt": 15.5, "bold": True, "color": fg_main}]],
                name=f"BentoSubTitle_{idx + 1}",
            )
            add_styled_textbox(
                slide, rx + 0.30, ry + 1.54, rw - 0.60, rh - 1.75,
                [[{"text": str(sc.get("desc", "")), "ea_font": body_font, "latin_font": _latin_font,
                   "size_pt": 12, "color": fg_sub}]],
                line_spacing=1.40, name=f"BentoSubDesc_{idx + 1}",
            )


# ---------------------------------------------------------------------------
# 2. Executive Native Chart + Insight Callout Page
# ---------------------------------------------------------------------------

def render_executive_chart_insight(
    slide,
    eyebrow: str,
    title: str,
    categories: Sequence[str],
    series_list: Sequence[Tuple[str, Sequence[float]]],
    insights: Sequence[Dict],
    chart_type: str = "column",
    dark_mode: Optional[bool] = None,
    bg_color: Optional[str] = None,
    palette: Optional[Sequence[str]] = None,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    latin_font: Optional[str] = None,
    title_size_pt: Optional[float] = None,
    top_offset: float = 0.0,
    theme: Optional[DeckTheme] = None,
) -> None:
    """
    Render a conclusion-first executive data slide:
      - Left 62%: 100% native editable PowerPoint <c:chart> (column / bar / line)
        with de-cluttered axes, direct data labels, and themed series colors.
      - Right 34%: 3 concise insights set against subtle top rules.
    Chart series use the theme palette first. The explicit palette still controls
    insight accents and supplies the series colors when no theme palette is set.
    """
    _dark = resolve_theme_value(dark_mode, theme, "dark_mode", False)
    fallback_palette = ((theme.accent, theme.accent_secondary) if theme is not None
                        else ("2563EB", "38BDF8", "818CF8"))
    series_palette = resolve_theme_value(None, theme, "chart_palette", ()) or palette or fallback_palette
    insight_palette = palette or series_palette
    _title_font = resolve_theme_value(title_font, theme, "title_font", "Microsoft YaHei")
    _body_font = resolve_theme_value(body_font, theme, "body_font", "Microsoft YaHei")
    _latin_font = resolve_theme_value(latin_font, theme, "latin_font", "Segoe UI")
    _title_size = resolve_theme_value(title_size_pt, theme, "title_size_pt", 26.0)

    dark_mode, title_font, body_font = _dark, _title_font, _body_font
    accent = insight_palette[0]
    bg1 = resolve_theme_value(bg_color, theme, "bg_primary", "090E1A" if dark_mode else "F8FAFC")
    bg2 = theme.bg_secondary if theme is not None else ("111A2E" if dark_mode else "F1F5F9")
    panel_bg = theme.surface if theme is not None else ("131D33" if dark_mode else "FFFFFF")
    panel_border = theme.border if theme is not None else ("233457" if dark_mode else "E2E8F0")
    fg_main = theme.text_primary if theme is not None else ("F8FAFC" if dark_mode else "0F172A")
    fg_sub = theme.text_secondary if theme is not None else ("94A3B8" if dark_mode else "475569")

    add_gradient_scrim(slide, 0.0, 0.0, W, H, stops=[(0, bg1, 100), (100, bg2, 100)], angle_deg=135)

    y0 = 0.58 + top_offset
    add_styled_textbox(
        slide, 0.70, y0, 6.00, 0.30,
        [[{"text": eyebrow, "latin_font": _latin_font, "ea_font": body_font,
           "size_pt": 10.5, "bold": True, "color": accent, "tracking_pt": 2.6}]],
        name="ChartEyebrow",
    )
    add_styled_textbox(
        slide, 0.70, y0 + 0.30, 11.90, 0.68,
        [[{"text": title, "ea_font": title_font, "latin_font": _latin_font,
           "size_pt": _title_size, "bold": True, "color": fg_main}]],
        name="ChartTitle",
    )

    body_y = y0 + 1.15
    body_h = H - body_y - 0.55
    chart_w = 7.65

    # Clean container behind native chart
    cpanel = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.70), Inches(body_y), Inches(chart_w), Inches(body_h)
    )
    cpanel.name = "ChartContainer"
    cpanel.adjustments[0] = 0.05
    _set_solid_fill(cpanel, panel_bg, alpha_pct=96)
    set_line_style(cpanel, panel_border, width_pt=1.0)
    set_shape_shadow(cpanel, blur_pt=14, dist_pt=4, angle_deg=90,
                     color="020617" if dark_mode else "94A3B8", alpha_pct=22 if dark_mode else 12)

    # Native editable PowerPoint Chart (<c:chart>)
    chart_data = CategoryChartData()
    chart_data.categories = list(categories)
    for s_name, s_vals in series_list:
        chart_data.add_series(s_name, list(s_vals))

    ct_map = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
    }
    xl_type = ct_map.get(chart_type.lower(), XL_CHART_TYPE.COLUMN_CLUSTERED)

    chart_shape = slide.shapes.add_chart(
        xl_type,
        Inches(0.95), Inches(body_y + 0.25), Inches(chart_w - 0.50), Inches(body_h - 0.45),
        chart_data,
    )
    chart_shape.name = "NativeDataChart"
    chart = chart_shape.chart
    chart.has_title = False
    chart.has_legend = len(series_list) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(11)
        chart.legend.font.name = body_font
        chart.legend.font.color.rgb = _rgb(fg_sub)

    plot = chart.plots[0]
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.font.size = Pt(10.5)
    dl.font.bold = True
    dl.font.name = _latin_font
    dl.font.color.rgb = _rgb(fg_main)
    if chart_type.lower() in ("column", "bar"):
        dl.position = XL_LABEL_POSITION.OUTSIDE_END

    for s_idx, series in enumerate(plot.series):
        color = _rgb(series_palette[s_idx % len(series_palette)])
        if chart_type.lower() == "line":
            series.format.line.color.rgb = color
            series.format.line.width = Pt(2.75)
            series.marker.format.fill.solid()
            series.marker.format.fill.fore_color.rgb = color
            series.marker.format.line.color.rgb = color
        else:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = color
            series.format.line.fill.background()

    # De-clutter axes (keep honest zero baseline on non-negative column/bar charts)
    val_ax = chart.value_axis
    all_vals = [v for _, s_vals in series_list for v in s_vals]
    if chart_type.lower() in ("column", "bar") and all_vals and min(all_vals) >= 0:
        val_ax.minimum_scale = 0.0
    val_ax.has_major_gridlines = True
    val_ax.major_gridlines.format.line.color.rgb = _rgb("1E293B" if dark_mode else "E2E8F0")
    val_ax.major_gridlines.format.line.width = Pt(0.75)
    val_ax.format.line.fill.background()
    val_ax.tick_labels.font.size = Pt(10)
    val_ax.tick_labels.font.name = _latin_font
    val_ax.tick_labels.font.color.rgb = _rgb(fg_sub)

    cat_ax = chart.category_axis
    cat_ax.has_major_gridlines = False
    cat_ax.format.line.color.rgb = _rgb("334155" if dark_mode else "CBD5E1")
    cat_ax.tick_labels.font.size = Pt(11)
    cat_ax.tick_labels.font.name = body_font
    cat_ax.tick_labels.font.color.rgb = _rgb(fg_main)

    # Right-side executive insights share a neutral top rule.
    rx = 0.70 + chart_w + 0.42
    rw = W - 0.70 - rx
    n_ins = min(3, len(insights))
    igap = 0.18
    ih = (body_h - igap * max(0, n_ins - 1)) / max(1, n_ins)

    for idx, ins in enumerate(insights[:3]):
        iy = body_y + idx * (ih + igap)
        ind_col = insight_palette[idx % len(insight_palette)]

        rule = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, Inches(rx), Inches(iy), Inches(rx + rw), Inches(iy)
        )
        rule.name = f"InsightRule_{idx + 1}"
        set_line_style(rule, panel_border, width_pt=0.5)
        rule.shadow.inherit = False

        add_styled_textbox(
            slide, rx, iy + 0.14, rw, 0.46,
            [[{"text": str(ins.get("kpi", "")), "latin_font": _latin_font, "ea_font": title_font,
               "size_pt": 24, "bold": True, "color": ind_col}]],
            name=f"InsightKpi_{idx + 1}",
        )
        add_styled_textbox(
            slide, rx, iy + 0.62, rw, 0.34,
            [[{"text": str(ins.get("title", "")), "ea_font": title_font, "latin_font": _latin_font,
               "size_pt": 13.5, "bold": True, "color": fg_main}]],
            name=f"InsightTitle_{idx + 1}",
        )
        add_styled_textbox(
            slide, rx, iy + 0.96, rw, max(0.45, ih - 1.04),
            [[{"text": str(ins.get("desc", "")), "ea_font": body_font, "latin_font": _latin_font,
               "size_pt": 11.5, "color": fg_sub}]],
            line_spacing=1.38, name=f"InsightDesc_{idx + 1}",
        )


# ---------------------------------------------------------------------------
# 3. Alternating Horizontal Milestone Timeline
# ---------------------------------------------------------------------------

def render_milestone_timeline(
    slide,
    eyebrow: str,
    title: str,
    milestones: Sequence[Dict],
    focus_index: int = -1,
    dark_mode: Optional[bool] = None,
    bg_color: Optional[str] = None,
    accent_color: Optional[str] = None,
    accent_color_2: Optional[str] = None,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    top_offset: float = 0.0,
    track_style: str = "wave",
    *,
    theme: Optional[DeckTheme] = None,
) -> List:
    """
    Render an open sculptural milestone timeline with native cubic Bezier curves and one focal node.
    track_style:
      - 'wave' (default): flowing sinusoidal cubic Bezier curve with crests/troughs & subtle area wash
      - 'ascending': graceful rising S-curve from bottom-left to upper-right with momentum wash
      - 'flat': minimal horizontal hairline axis
    milestones: list of dicts {"date": str, "title": str, "desc": str}
    Returns one editable TimelineCard text shape per milestone for optional
    sequential entrance animations.
    """
    if track_style not in ("wave", "ascending", "flat"):
        raise ValueError(f"Unsupported track_style: {track_style!r} (expected 'wave', 'ascending', or 'flat')")

    dark_mode = resolve_theme_value(dark_mode, theme, "dark_mode", False)
    accent_color = resolve_theme_value(accent_color, theme, "accent", "2563EB")
    accent_color_2 = resolve_theme_value(accent_color_2, theme, "accent_secondary", "38BDF8")
    title_font = resolve_theme_value(title_font, theme, "title_font", "Microsoft YaHei")
    body_font = resolve_theme_value(body_font, theme, "body_font", "Microsoft YaHei")
    latin_font = resolve_theme_value(None, theme, "latin_font", None)
    label_font = resolve_theme_value(None, theme, "latin_font", "Segoe UI")
    title_size = resolve_theme_value(None, theme, "title_size_pt", 28.0)
    bg1 = resolve_theme_value(bg_color or None, theme, "bg_primary", "090E1A" if dark_mode else "F8FAFC")
    bg2 = resolve_theme_value(None, theme, "bg_secondary", "111A2E" if dark_mode else "EEF2F8")
    fg_main = resolve_theme_value(None, theme, "text_primary", "F8FAFC" if dark_mode else "0F172A")
    fg_sub = resolve_theme_value(None, theme, "text_secondary", "94A3B8" if dark_mode else "475569")

    add_gradient_scrim(slide, 0.0, 0.0, W, H, stops=[(0, bg1, 100), (100, bg2, 100)], angle_deg=135)

    y0 = 0.58 + top_offset
    add_styled_textbox(
        slide, 0.70, y0, 6.00, 0.30,
        [[{"text": eyebrow, "ea_font": body_font, "latin_font": label_font,
           "size_pt": 10.5, "bold": True, "color": accent_color, "tracking_pt": 2.6}]],
        name="TimelineEyebrow",
    )
    add_styled_textbox(
        slide, 0.70, y0 + 0.30, 11.90, 0.68,
        [[{"text": title, "ea_font": title_font, "latin_font": latin_font, "size_pt": title_size, "bold": True, "color": fg_main}]],
        name="TimelineTitle",
    )

    n = min(5, len(milestones))
    if n == 0:
        return []

    mid_y = 4.46 + top_offset * 0.32
    margin_x = 1.45
    track_w = W - 2 * margin_x
    step_x = track_w / max(1, n - 1)
    block_w = min(2.95, max(2.25, (W - 1.40) / max(2, n) * 1.12))
    block_h = 1.38

    def hairline(name, x1, y1, x2, y2, col=None, alpha=45, width=0.5):
        line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(Inches, (x1, y1, x2, y2)))
        line.name = name
        set_line_style(line, col or fg_sub, width_pt=width, alpha_pct=alpha)
        line.shadow.inherit = False

    # Compute node positions & label placement side
    node_pts: List[Tuple[float, float, bool]] = []
    for idx in range(n):
        nx = margin_x + idx * step_x if n > 1 else W / 2.0
        is_top = (idx % 2 == 0)
        if track_style == "wave":
            amp = 0.46
            ny = mid_y - amp if is_top else mid_y + amp
        elif track_style == "ascending":
            t = idx / float(max(1, n - 1)) if n > 1 else 0.5
            # Smooth ascending S-profile (low left -> high right) with alternating labels (zero overlap)
            lift = 3 * t * t - 2 * t * t * t
            ny = (mid_y + 0.52) - 1.04 * lift
        else:
            ny = mid_y
        node_pts.append((nx, ny, is_top))

    if track_style == "flat":
        hairline("!!TimelineRail", margin_x, mid_y, W - margin_x, mid_y)
    else:
        # Full-bleed C1-continuous cubic Bezier curve flowing seamlessly off both slide edges
        rail_x0, rail_x1 = 0.0, W
        if track_style == "wave":
            lead_y0 = mid_y + 0.06
            lead_y1 = mid_y - 0.06 if (n % 2 == 0) else mid_y + 0.06
        else:
            lead_y0 = node_pts[0][1] + 0.14
            lead_y1 = node_pts[-1][1] - 0.14

        curve_pts = [(rail_x0, lead_y0)] + [(x, y) for x, y, _ in node_pts] + [(rail_x1, lead_y1)]
        box_x, box_w = rail_x0, rail_x1 - rail_x0
        box_y_top = min(y for _, y in curve_pts) - 0.06
        box_y_bot = H
        box_h = max(0.80, box_y_bot - box_y_top)

        def _norm(px: float, py: float) -> Tuple[float, float]:
            return ((px - box_x) / box_w, (py - box_y_top) / box_h)

        stroke_cmds: List[Tuple] = [("M", *_norm(*curve_pts[0]))]
        for i in range(len(curve_pts) - 1):
            x0, y0_p = curve_pts[i]
            x1, y1_p = curve_pts[i + 1]
            dx = (x1 - x0) * 0.48
            c1 = _norm(x0 + dx, y0_p)
            c2 = _norm(x1 - dx, y1_p)
            p2 = _norm(x1, y1_p)
            stroke_cmds.append(("C", c1[0], c1[1], c2[0], c2[1], p2[0], p2[1]))

        # 1. Soft translucent area wash beneath curve (adds sculptural landscape/momentum depth)
        area_cmds = [("M", 0.0, 1.0), ("L", *_norm(*curve_pts[0]))] + stroke_cmds[1:] + [("L", 1.0, 1.0)]
        wash_alpha = 14 if dark_mode else 10
        add_bezier_shape(
            slide, box_x, box_y_top, box_w, box_h, area_cmds,
            closed=True,
            grad_stops=[(0, accent_color, wash_alpha), (55, accent_color_2, max(3, wash_alpha // 2)), (100, bg2, 0)],
            grad_angle=90,
            stroke=None,
            name="BgTimelineWaveWash",
        )

        # 2. Flowing native cubic Bezier gradient curve rail
        add_bezier_shape(
            slide, box_x, box_y_top, box_w, box_h, stroke_cmds,
            closed=False,
            fill=None,
            stroke=None,
            stroke_pt=2.0,
            stroke_grad=[(0, accent_color, 85), (50, accent_color_2, 92), (100, accent_color, 85)],
            grad_angle=0,
            name="!!TimelineRail",
        )

    created_cards = []
    for idx, (ms, (nx, ny, is_top)) in enumerate(zip(milestones[:n], node_pts)):
        is_focus = (idx == focus_index)
        stem_h = 0.28 if track_style != "flat" else 0.40
        tip_y = ny - stem_h if is_top else ny + stem_h
        cx = max(0.65, min(W - 0.65 - block_w, nx - block_w / 2))

        hairline(
            f"TimelineStem_{idx + 1}", nx, min(ny, tip_y), nx, max(ny, tip_y),
            col=accent_color if is_focus else fg_sub, alpha=70 if is_focus else 42,
            width=0.75 if is_focus else 0.5,
        )
        hairline(
            f"TimelineRule_{idx + 1}", cx, tip_y, cx + block_w, tip_y,
            col=accent_color if is_focus else fg_sub, alpha=82 if is_focus else 38,
            width=1.0 if is_focus else 0.5,
        )

        # Subtle glowing halo ring on focal node
        if is_focus:
            hr = 0.21
            halo = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(nx - hr), Inches(ny - hr), Inches(hr * 2), Inches(hr * 2)
            )
            halo.name = f"BgTimelineHalo_{idx + 1}"
            _set_solid_fill(halo, accent_color, alpha_pct=20 if dark_mode else 16)
            set_line_style(halo, None)
            halo.shadow.inherit = False

        nr = 0.095 if is_focus else 0.062
        node = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(nx - nr), Inches(ny - nr), Inches(nr * 2), Inches(nr * 2)
        )
        node.name = f"!!TimelineNode_{idx + 1}"
        if is_focus:
            set_gradient_fill(node, [(0, accent_color, 100), (100, accent_color_2, 95)], angle_deg=135)
            set_line_style(node, bg1, width_pt=1.5)
        else:
            _set_solid_fill(node, bg1, alpha_pct=100)
            set_line_style(node, accent_color, width_pt=1.75, alpha_pct=85)
        node.shadow.inherit = False

        cy = tip_y - block_h - 0.10 if is_top else tip_y + 0.10
        # Clamp vertically to guarantee zero overlap with title or slide bottom
        cy = max(y0 + 1.12, min(H - 0.42 - block_h, cy))
        card = add_styled_textbox(
            slide, cx, cy, block_w, block_h,
            [
                [{"text": str(ms.get("date", "")), "ea_font": title_font, "latin_font": label_font,
                  "size_pt": 12.5 if is_focus else 11.5, "bold": True,
                  "color": accent_color if is_focus else fg_sub, "tracking_pt": 0.6}],
                [{"text": str(ms.get("title", "")), "ea_font": title_font, "latin_font": latin_font,
                  "size_pt": 16.5 if is_focus else 15.5, "bold": True, "color": fg_main}],
                [{"text": str(ms.get("desc", "")), "ea_font": body_font, "latin_font": latin_font,
                  "size_pt": 11.5, "color": fg_sub}],
            ],
            line_spacing=1.28,
            space_after_pt=3.0,
            name=f"TimelineCard_{idx + 1}",
        )
        card.text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM if is_top else MSO_ANCHOR.TOP
        created_cards.append(card)

    return created_cards


# ---------------------------------------------------------------------------
# 4. Focused Before/After Native Chart + Click-Revealed Single Takeaway
# ---------------------------------------------------------------------------

def format_savings_summary(old_value: float, new_value: float, unit: str = "分钟") -> Dict:
    """
    Single-source-of-truth formatter for Before -> After savings comparisons.
    Uses exact percentage when integer-exact (e.g. 12 -> 9 => '节省 3 分钟（25%）')
    and prefixed '约 ' when rounded (e.g. 12 -> 10 => '节省 2 分钟（约 17%）').
    """
    saved = old_value - new_value

    def _fmt_num(v: float) -> str:
        return str(int(round(v))) if abs(v - round(v)) < 1e-6 else f"{v:g}"

    if old_value > 0:
        pct_exact_float = (saved / float(old_value)) * 100.0
        pct_rounded = int(round(pct_exact_float))
        is_exact = abs(pct_exact_float - pct_rounded) < 1e-6
        pct_str = f"{pct_rounded}%" if is_exact else f"约 {pct_rounded}%"
    else:
        pct_rounded = 0
        is_exact = True
        pct_str = "0%"

    saved_str = _fmt_num(saved)
    old_str = _fmt_num(old_value)
    new_str = _fmt_num(new_value)
    headline = f"节省 {saved_str} {unit}（{pct_str}）"
    delta_badge = f"-{saved_str} {unit}" if saved >= 0 else f"+{_fmt_num(-saved)} {unit}"
    return {
        "old_value": old_value,
        "new_value": new_value,
        "saved_value": saved,
        "old_str": old_str,
        "new_str": new_str,
        "saved_str": saved_str,
        "pct_rounded": pct_rounded,
        "pct_is_exact": is_exact,
        "pct_str": pct_str,
        "headline": headline,
        "delta_badge": delta_badge,
    }


def _set_plot_area_manual_layout(chart, x: float, y: float, w: float, h: float) -> None:
    """Set explicit inner manualLayout on <c:plotArea> so overlay annotations align accurately."""
    plot_area = chart._chartSpace.find(f".//{{{C_NS}}}plotArea")
    if plot_area is None:
        return
    for ex in plot_area.findall(f"{{{C_NS}}}layout"):
        plot_area.remove(ex)
    layout = etree.Element(f"{{{C_NS}}}layout")
    ml = etree.SubElement(layout, f"{{{C_NS}}}manualLayout")
    etree.SubElement(ml, f"{{{C_NS}}}layoutTarget", val="inner")
    etree.SubElement(ml, f"{{{C_NS}}}xMode", val="edge")
    etree.SubElement(ml, f"{{{C_NS}}}yMode", val="edge")
    etree.SubElement(ml, f"{{{C_NS}}}x", val=f"{x:.4f}")
    etree.SubElement(ml, f"{{{C_NS}}}y", val=f"{y:.4f}")
    etree.SubElement(ml, f"{{{C_NS}}}w", val=f"{w:.4f}")
    etree.SubElement(ml, f"{{{C_NS}}}h", val=f"{h:.4f}")
    plot_area.insert(0, layout)


def render_before_after_chart_takeaway(
    slide,
    eyebrow: str,
    title: str,
    old_label: str,
    new_label: str,
    old_value: float,
    new_value: float,
    unit: str = "分钟",
    series_name: str = "单次更换耗时（分钟）",
    chart_note: str = "单位：分钟（示例数据，可在 PowerPoint 中直接编辑数据）",
    takeaway_eyebrow: str = "核心结论 · 示例数据",
    takeaway_desc: Optional[str] = None,
    takeaway_meta: str = "示例数据 · 与左侧原生图表同源生成",
    reveal_on_click: bool = True,
    reveal_dur_ms: int = 480,
    dark_mode: Optional[bool] = None,
    bg_color: Optional[str] = None,
    palette: Optional[Sequence[str]] = None,
    highlight_color: Optional[str] = None,
    title_font: Optional[str] = None,
    body_font: Optional[str] = None,
    latin_font: Optional[str] = None,
    title_size_pt: Optional[float] = None,
    top_offset: float = 0.0,
    theme: Optional[DeckTheme] = None,
) -> Dict:
    """
    Render a focused 2-value Before/After native chart comparison slide:
      - Visible from start: neutral comparison header + native editable column chart
        (zero baseline, both values clearly labeled directly above each bar).
      - Revealed together on 1st click (if `reveal_on_click=True`):
          1. Small native chart annotation connecting the two bar heights (dashed guides,
             vertical drop arrow, and delta pill such as '-3 分钟').
          2. Single high-clarity takeaway card on the right (e.g. '节省 3 分钟（25%）'
             or '节省 2 分钟（约 17%）'), derived from the exact same `(old_value, new_value)` input.
    """
    summary = format_savings_summary(old_value, new_value, unit=unit)

    _dark = resolve_theme_value(dark_mode, theme, "dark_mode", False)
    _palette = resolve_theme_value(palette, theme, "chart_palette", ("64748B", "0D9488", "EA580C"))
    _accent = resolve_theme_value(None, theme, "accent", _palette[1] if len(_palette) > 1 else "0D9488")
    _hl = highlight_color or (_palette[2] if len(_palette) > 2 else "EA580C")
    _title_font = resolve_theme_value(title_font, theme, "title_font", "Noto Sans SC Bold")
    _body_font = resolve_theme_value(body_font, theme, "body_font", "Microsoft YaHei")
    _latin_font = resolve_theme_value(latin_font, theme, "latin_font", "Segoe UI")
    _title_size = resolve_theme_value(title_size_pt, theme, "title_size_pt", 28.0)

    bg1 = resolve_theme_value(bg_color, theme, "bg_primary", "090E1A" if _dark else "F4F9FC")
    bg2 = theme.bg_secondary if theme is not None else ("111A2E" if _dark else "E7F2F7")
    panel_bg = theme.surface if theme is not None else ("131D33" if _dark else "FFFFFF")
    panel_border = theme.border if theme is not None else ("233457" if _dark else "CBDCE6")
    fg_main = theme.text_primary if theme is not None else ("F8FAFC" if _dark else "0F172A")
    fg_sub = theme.text_secondary if theme is not None else ("94A3B8" if _dark else "475569")

    add_gradient_scrim(slide, 0.0, 0.0, W, H, stops=[(0, bg1, 100), (100, bg2, 100)], angle_deg=135)

    # Header (always visible from start)
    y0 = 0.56 + top_offset
    add_styled_textbox(
        slide, 0.70, y0, 8.00, 0.30,
        [[{"text": eyebrow, "latin_font": _latin_font, "ea_font": _body_font,
           "size_pt": 10.5, "bold": True, "color": _accent, "tracking_pt": 2.4}]],
        name="ChartEyebrow",
    )
    add_styled_textbox(
        slide, 0.70, y0 + 0.30, 11.90, 0.66,
        [[{"text": title, "ea_font": _title_font, "latin_font": _latin_font,
           "size_pt": _title_size, "bold": True, "color": fg_main}]],
        name="ChartTitle",
    )

    body_y = y0 + 1.12
    body_h = H - body_y - 0.54
    chart_box_x, chart_box_w = 0.70, 7.50

    # Left chart card container (visible from start)
    cpanel = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(chart_box_x), Inches(body_y), Inches(chart_box_w), Inches(body_h)
    )
    cpanel.name = "ChartContainer"
    cpanel.adjustments[0] = 0.045
    _set_solid_fill(cpanel, panel_bg, alpha_pct=98)
    set_line_style(cpanel, panel_border, width_pt=1.0)
    set_shape_shadow(cpanel, blur_pt=14, dist_pt=4, angle_deg=90,
                     color="020617" if _dark else "94A3B8", alpha_pct=22 if _dark else 12)

    add_styled_textbox(
        slide, chart_box_x + 0.32, body_y + 0.22, chart_box_w - 0.64, 0.30,
        [[{"text": chart_note, "ea_font": _body_font, "latin_font": _latin_font,
           "size_pt": 11.0, "color": fg_sub}]],
        name="ChartUnitNote",
    )

    # Native editable PowerPoint Column Chart (2 categories, 1 series, zero baseline)
    chart_x = chart_box_x + 0.28
    chart_y = body_y + 0.56
    chart_w = chart_box_w - 0.56
    chart_h = body_h - 0.74

    chart_data = CategoryChartData()
    chart_data.categories = [old_label, new_label]
    chart_data.add_series(series_name, [old_value, new_value])

    chart_shape = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(chart_x), Inches(chart_y), Inches(chart_w), Inches(chart_h),
        chart_data,
    )
    chart_shape.name = "NativeDataChart"
    chart = chart_shape.chart
    chart.has_title = False
    chart.has_legend = False

    plot = chart.plots[0]
    plot.gap_width = 120
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.number_format = f'0" {unit}"'
    dl.number_format_is_linked = False
    dl.font.size = Pt(14)
    dl.font.bold = True
    dl.font.name = _body_font
    dl.font.color.rgb = _rgb(fg_main)

    # Distinct colors per bar (old = muted slate, new = primary aqua/teal)
    series = plot.series[0]
    bar_colors = [_palette[0], _palette[1] if len(_palette) > 1 else _accent]
    for p_idx, col_hex in enumerate(bar_colors):
        pt = series.points[p_idx]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = _rgb(col_hex)
        pt.format.line.fill.background()

    # Honest zero baseline + clean explicit scale ceiling for exact annotation math
    max_val = max(old_value, new_value, 1.0)
    if max_val <= 13.0:
        max_scale, major_unit = 16.0, 4.0
    else:
        step = max(2.0, math.ceil((max_val * 1.32) / 4.0 / 2.0) * 2.0)
        max_scale, major_unit = step * 4.0, step

    val_ax = chart.value_axis
    val_ax.minimum_scale = 0.0
    val_ax.maximum_scale = max_scale
    val_ax.major_unit = major_unit
    val_ax.has_major_gridlines = True
    val_ax.major_gridlines.format.line.color.rgb = _rgb("1E293B" if _dark else "E2E8F0")
    val_ax.major_gridlines.format.line.width = Pt(0.75)
    val_ax.format.line.fill.background()
    val_ax.tick_labels.font.size = Pt(10.5)
    val_ax.tick_labels.font.name = _latin_font
    val_ax.tick_labels.font.color.rgb = _rgb(fg_sub)

    cat_ax = chart.category_axis
    cat_ax.has_major_gridlines = False
    cat_ax.format.line.color.rgb = _rgb("334155" if _dark else "CBD5E1")
    cat_ax.tick_labels.font.size = Pt(13)
    cat_ax.tick_labels.font.bold = True
    cat_ax.tick_labels.font.name = _body_font
    cat_ax.tick_labels.font.color.rgb = _rgb(fg_main)

    # Explicit inner plotArea manualLayout for sub-millimeter annotation alignment
    ml_x, ml_y, ml_w, ml_h = 0.095, 0.090, 0.855, 0.775
    _set_plot_area_manual_layout(chart, ml_x, ml_y, ml_w, ml_h)

    pa_left = chart_x + ml_x * chart_w
    pa_top = chart_y + ml_y * chart_h
    pa_w = ml_w * chart_w
    pa_h = ml_h * chart_h
    pa_bot = pa_top + pa_h

    cat_slot = pa_w / 2.0
    bar_w = cat_slot / (1.0 + plot.gap_width / 100.0)
    bar0_cx = pa_left + 0.25 * pa_w
    bar1_cx = pa_left + 0.75 * pa_w
    bar0_right = bar0_cx + bar_w / 2.0
    bar1_left = bar1_cx - bar_w / 2.0
    bar0_top = pa_bot - (old_value / max_scale) * pa_h
    bar1_top = pa_bot - (new_value / max_scale) * pa_h

    # -----------------------------------------------------------------------
    # Small Annotation Connecting the Two Bar Values (fades in on 1st click)
    # -----------------------------------------------------------------------
    reveal_shapes = []
    arrow_x = bar1_left - 0.30
    y_hi = min(bar0_top, bar1_top)
    y_lo = max(bar0_top, bar1_top)
    drop_h = max(0.18, y_lo - y_hi)

    # Top dashed extension line from old-bar top edge across to drop arrow
    top_line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(bar0_right + 0.05), Inches(bar0_top),
        Inches(arrow_x), Inches(bar0_top),
    )
    top_line.name = "DiffTopGuide"
    set_line_style(top_line, color=_hl, width_pt=1.5, dashed="dash")
    top_line.shadow.inherit = False
    reveal_shapes.append(top_line)

    # Bottom dashed tick from drop arrow to new-bar top edge
    bot_line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(arrow_x), Inches(bar1_top),
        Inches(bar1_left - 0.05), Inches(bar1_top),
    )
    bot_line.name = "DiffBottomGuide"
    set_line_style(bot_line, color=_hl, width_pt=1.5, dashed="dash")
    bot_line.shadow.inherit = False
    reveal_shapes.append(bot_line)

    # Vertical difference stem + downward (or upward) triangle pointer
    head_h = min(0.13, drop_h * 0.34)
    head_w = 0.14
    stem_h = max(0.05, drop_h - head_h)
    is_decrease = new_value <= old_value

    stem_y = y_hi if is_decrease else (y_hi + head_h)
    stem = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(arrow_x - 0.015), Inches(stem_y), Inches(0.03), Inches(stem_h),
    )
    stem.name = "DiffArrowStem"
    _set_solid_fill(stem, _hl, alpha_pct=100)
    set_line_style(stem, None)
    stem.shadow.inherit = False
    reveal_shapes.append(stem)

    head_y = (y_lo - head_h) if is_decrease else y_hi
    head = slide.shapes.add_shape(
        MSO_SHAPE.ISOSCELES_TRIANGLE,
        Inches(arrow_x - head_w / 2.0), Inches(head_y), Inches(head_w), Inches(head_h),
    )
    head.name = "DiffArrowHead"
    head.rotation = 180 if is_decrease else 0
    _set_solid_fill(head, _hl, alpha_pct=100)
    set_line_style(head, None)
    head.shadow.inherit = False
    reveal_shapes.append(head)

    # Compact delta pill nestled cleanly in the open gap between the two bars
    gap_open_w = max(0.60, (arrow_x - 0.12) - (bar0_right + 0.12))
    badge_w = min(1.06, gap_open_w)
    badge_h = 0.36
    badge_x = (bar0_right + 0.12) + (gap_open_w - badge_w) / 2.0
    badge_y = (y_hi + y_lo) / 2.0 - badge_h / 2.0

    badge_bg = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(badge_x), Inches(badge_y), Inches(badge_w), Inches(badge_h),
    )
    badge_bg.name = "DiffBadgeBg"
    badge_bg.adjustments[0] = 0.48
    _set_solid_fill(badge_bg, "2B170B" if _dark else "FFF7ED", alpha_pct=98)
    set_line_style(badge_bg, color=_hl, width_pt=1.35)
    badge_bg.shadow.inherit = False
    reveal_shapes.append(badge_bg)

    badge_tb = add_styled_textbox(
        slide, badge_x + 0.04, badge_y + 0.04, badge_w - 0.08, badge_h - 0.06,
        [[{"text": summary["delta_badge"], "ea_font": _title_font, "latin_font": _latin_font,
           "size_pt": 11.5, "bold": True, "color": _hl}]],
        align=PP_ALIGN.CENTER, name="DiffBadgeText",
    )
    reveal_shapes.append(badge_tb)

    # -----------------------------------------------------------------------
    # Right Single Focused Takeaway Card (replaces 3 insight cards; fades in on 1st click)
    # -----------------------------------------------------------------------
    rx = chart_box_x + chart_box_w + 0.38
    rw = W - 0.70 - rx
    inner_w = rw - 0.68

    # Size headline cleanly so both '节省 3 分钟（25%）' and '节省 2 分钟（约 17%）' fit on 1 line
    hero_pt = 23.0 if len(summary["headline"]) >= 11 else 25.0
    hero_paras = [[{"text": summary["headline"], "ea_font": _title_font, "latin_font": _latin_font,
                    "size_pt": hero_pt, "bold": True, "color": _accent}]]
    m_hero = measure_text_box(hero_paras, w=inner_w, line_spacing=1.20)
    if m_hero["line_count"] > 1:
        hero_pt = 21.0
        hero_paras = [[{"text": summary["headline"], "ea_font": _title_font, "latin_font": _latin_font,
                        "size_pt": hero_pt, "bold": True, "color": _accent}]]
        m_hero = measure_text_box(hero_paras, w=inner_w, line_spacing=1.20)
    hero_h = max(0.54, m_hero["required_height_in"] + 0.10)

    resolved_desc = takeaway_desc or (
        f"示例数据：单次滤芯更换与检漏耗时由旧流程 {summary['old_str']} {unit}缩短至新流程 {summary['new_str']} {unit}，"
        "底部快接锁环免工具操作大幅简化拆装与复检步骤。"
    )
    desc_paras = [[{"text": resolved_desc, "ea_font": _body_font, "latin_font": _latin_font,
                    "size_pt": 13.5, "color": fg_sub}]]
    m_desc = measure_text_box(desc_paras, w=inner_w, line_spacing=1.52)
    desc_h = max(0.95, m_desc["required_height_in"] + 0.12)

    card_h = max(3.85, 0.76 + hero_h + 0.76 + desc_h + 0.78)
    card_y = body_y + max(0.0, (body_h - card_h) / 2.0)

    tcard = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(card_y), Inches(rw), Inches(card_h)
    )
    tcard.name = "TakeawayCard"
    tcard.adjustments[0] = 0.06
    _set_solid_fill(tcard, panel_bg, alpha_pct=98)
    set_line_style(tcard, color=_accent, width_pt=1.6)
    set_shape_shadow(tcard, blur_pt=16, dist_pt=5, angle_deg=90,
                     color="020617" if _dark else "94A3B8", alpha_pct=28 if _dark else 16)
    reveal_shapes.append(tcard)

    t_eyebrow = add_styled_textbox(
        slide, rx + 0.34, card_y + 0.34, inner_w, 0.30,
        [[{"text": takeaway_eyebrow, "ea_font": _body_font, "latin_font": _latin_font,
           "size_pt": 10.5, "bold": True, "color": _hl, "tracking_pt": 1.8}]],
        name="TakeawayEyebrow",
    )
    reveal_shapes.append(t_eyebrow)

    t_hero = add_styled_textbox(
        slide, rx + 0.34, card_y + 0.72, inner_w, hero_h,
        hero_paras, line_spacing=1.20, name="TakeawayHeadline",
    )
    reveal_shapes.append(t_hero)

    # Compact Before -> After pill strip
    strip_y = card_y + 0.72 + hero_h + 0.18
    strip_bg = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx + 0.34), Inches(strip_y), Inches(inner_w), Inches(0.46)
    )
    strip_bg.name = "TakeawayCompareStrip"
    strip_bg.adjustments[0] = 0.25
    _set_solid_fill(strip_bg, "1E293B" if _dark else "F1F5F9", alpha_pct=100)
    set_line_style(strip_bg, color=panel_border, width_pt=0.8)
    strip_bg.shadow.inherit = False
    reveal_shapes.append(strip_bg)

    strip_tb = add_styled_textbox(
        slide, rx + 0.48, strip_y + 0.08, inner_w - 0.28, 0.32,
        [[
            {"text": f"旧流程 {summary['old_str']} {unit}", "ea_font": _body_font, "latin_font": _latin_font,
             "size_pt": 12.5, "bold": True, "color": fg_sub},
            {"text": "   →   ", "ea_font": _body_font, "latin_font": _latin_font,
             "size_pt": 12.5, "bold": True, "color": _hl},
            {"text": f"新流程 {summary['new_str']} {unit}", "ea_font": _body_font, "latin_font": _latin_font,
             "size_pt": 12.5, "bold": True, "color": _accent},
        ]],
        align=PP_ALIGN.CENTER, name="TakeawayCompareText",
    )
    reveal_shapes.append(strip_tb)

    desc_y = strip_y + 0.46 + 0.26
    t_desc = add_styled_textbox(
        slide, rx + 0.34, desc_y, inner_w, desc_h,
        desc_paras, line_spacing=1.52, name="TakeawayDesc",
    )
    reveal_shapes.append(t_desc)

    t_meta = add_styled_textbox(
        slide, rx + 0.34, card_y + card_h - 0.46, inner_w, 0.28,
        [[{"text": takeaway_meta, "ea_font": _body_font, "latin_font": _latin_font,
           "size_pt": 9.8, "color": fg_sub}]],
        name="TakeawayMeta",
    )
    reveal_shapes.append(t_meta)

    if reveal_on_click:
        tl = SlideTimeline(slide)
        for idx_r, sh in enumerate(reveal_shapes):
            tl.add(
                sh,
                effect="fade_in",
                trigger="on_click" if idx_r == 0 else "with_previous",
                dur_ms=reveal_dur_ms,
                delay_ms=0,
            )
        tl.apply()

    return {
        "summary": summary,
        "chart_scale": (0.0, max_scale),
        "bar_tops": (round(bar0_top, 3), round(bar1_top, 3)),
        "reveal_shape_count": len(reveal_shapes),
        "reveal_on_click": reveal_on_click,
    }
