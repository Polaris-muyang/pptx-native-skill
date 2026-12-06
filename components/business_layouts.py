"""Editable table, comparison, and closing slides for 16:9 presentations."""

from math import isfinite
from typing import Optional

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from .deck_theme import DeckTheme, EXECUTIVE_SLATE_LIGHT
from ooxml_visual_kit import (
    add_radial_glow,
    add_styled_textbox,
    measure_text_box,
    set_line_style,
    set_shape_alpha,
    style_run,
)

W, H = 13.333, 7.5
MARGIN = 0.70
CONTENT_W = W - 2 * MARGIN


def _panel(slide, name, x, y, w, h, fill, line=None, line_width=0.75):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(fill)
    set_line_style(shape, line, width_pt=line_width)
    shape.shadow.inherit = False
    return shape


def _tint(base, accent, share):
    channels = (round(int(base[i:i + 2], 16) * (1 - share) + int(accent[i:i + 2], 16) * share)
                for i in (0, 2, 4))
    return "".join(f"{channel:02X}" for channel in channels)


def _paragraphs(lines, theme, size, color, *, bold=False, title=False):
    font = theme.title_font if title else theme.body_font
    return [[{"text": str(line), "size_pt": size, "color": color, "bold": bold,
              "ea_font": font, "latin_font": theme.latin_font}] for line in lines]


def _text(slide, name, x, y, w, max_h, lines, theme, size, color, *,
          bold=False, title=False, align=PP_ALIGN.LEFT, space_after=0, minimum=None):
    while True:
        paragraphs = _paragraphs(lines, theme, size, color, bold=bold, title=title)
        fit = measure_text_box(paragraphs, w, max_h, line_spacing=1.14, space_after_pt=space_after)
        if not fit["overflow"]:
            height = min(max_h, fit["required_height_in"] + 0.05)
            add_styled_textbox(slide, x, y, w, height, paragraphs, align=align,
                               line_spacing=1.14, space_after_pt=space_after, name=name)
            return height
        if minimum is None or size <= minimum:
            raise ValueError(f"{name} exceeds its text box. Shorten the copy or add another slide.")
        size = max(size - 0.5, minimum)


def _header(slide, theme, title, eyebrow, prefix):
    _panel(slide, f"{prefix}Background", 0, 0, W, H, theme.bg_primary)
    if eyebrow:
        _text(slide, f"{prefix}Eyebrow", MARGIN, 0.27, CONTENT_W, 0.26,
              (eyebrow,), theme, 10, theme.accent, bold=True)
    _text(slide, f"{prefix}Title", MARGIN, 0.55, CONTENT_W, 1.02,
          str(title).splitlines() or ("",), theme, theme.title_size_pt, theme.text_primary,
          bold=True, title=True)


def _cell_rules(cell, color):
    properties = cell._tc.get_or_add_tcPr()
    for index, side in enumerate(("lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr")):
        line = OxmlElement(f"a:{side}")
        if side == "lnB":
            line.set("w", str(int(Pt(0.75))))
            fill = OxmlElement("a:solidFill")
            rgb = OxmlElement("a:srgbClr")
            rgb.set("val", color)
            fill.append(rgb)
            line.append(fill)
        else:
            line.append(OxmlElement("a:noFill"))
        properties.insert(index, line)


def render_native_table_slide(
    slide, *, title, headers, rows, eyebrow="", footnote="", highlight_col=None,
    highlight_row=None, col_widths=None, theme: Optional[DeckTheme] = None,
):
    """Render an editable native table. Highlights use zero-based data indices."""
    t = theme or EXECUTIVE_SLATE_LIGHT
    headers = tuple(headers)
    rows = [tuple(row) for row in rows]
    if not headers or any(len(row) != len(headers) for row in rows):
        raise ValueError("Each data row must have the same number of cells as the nonempty header")
    if highlight_col is not None and not 0 <= highlight_col < len(headers):
        raise ValueError("highlight_col is outside the table")
    if highlight_row is not None and not 0 <= highlight_row < len(rows):
        raise ValueError("highlight_row is outside the data rows")
    weights = [float(width) for width in col_widths] if col_widths is not None else [1.0] * len(headers)
    if len(weights) != len(headers) or any(not isfinite(weight) or weight <= 0 for weight in weights):
        raise ValueError("col_widths must supply one positive width or weight per column")
    widths = [CONTENT_W * (weight / sum(weights)) for weight in weights]
    grid = [headers, *rows]
    table_y = 1.78
    height_limit = 4.86 if footnote else 5.13
    heights = []
    for i, row in enumerate(grid):
        cells = []
        for value, width in zip(row, widths):
            paragraphs = _paragraphs(str(value).splitlines() or ("",), t, 12.5, t.text_primary, bold=i == 0)
            fit = measure_text_box(paragraphs, width, line_spacing=1.12, margin_h_in=0.15, margin_v_in=0.10)
            if fit["width_overflow"]:
                raise ValueError(f"Table row {i} contains text too wide for its column")
            cells.append(fit["required_height_in"])
        heights.append(max(0.50 if i else 0.56, max(cells) + 0.10))
    if sum(heights) > height_limit:
        raise ValueError("The native table exceeds one slide. Divide the rows across slides.")
    if len(grid) > 1:
        extra = min(0.24, (height_limit - sum(heights)) / (len(grid) - 1))
        heights[1:] = [height + extra for height in heights[1:]]

    _header(slide, t, title, eyebrow, "Table")
    frame = slide.shapes.add_table(len(grid), len(headers), Inches(MARGIN), Inches(table_y),
                                   Inches(CONTENT_W), Inches(sum(heights)))
    frame.name = "NativeBusinessTable"
    table = frame.table
    table.first_row = table.last_row = table.first_col = table.last_col = False
    table.horz_banding = table.vert_banding = False
    for column, width in zip(table.columns, widths):
        column.width = Inches(width)
    for row_index, values in enumerate(grid):
        table.rows[row_index].height = Inches(heights[row_index])
        for col_index, value in enumerate(values):
            cell = table.cell(row_index, col_index)
            cell.margin_left = cell.margin_right = Inches(0.15)
            cell.margin_top = cell.margin_bottom = Inches(0.10)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            header = row_index == 0
            is_hcol = col_index == highlight_col
            is_hrow = (not header) and (row_index - 1 == highlight_row)
            if header:
                base = t.surface if t.dark_mode else t.bg_secondary
                fill = _tint(base, t.accent, 0.12) if is_hcol else base
                text_color = t.accent if is_hcol else t.text_primary
                is_bold = True
            elif is_hcol and is_hrow:
                fill = _tint(t.bg_primary, t.accent, 0.21)
                text_color = t.accent
                is_bold = True
            elif is_hrow:
                fill = _tint(t.bg_primary, t.accent, 0.11)
                text_color = t.text_primary
                is_bold = col_index == 0
            elif is_hcol:
                fill = _tint(t.bg_primary, t.accent, 0.06)
                text_color = t.text_primary
                is_bold = False
            else:
                fill = t.bg_primary
                text_color = t.text_primary
                is_bold = False
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(fill)
            _cell_rules(cell, t.border)
            cell.text_frame.word_wrap = True
            for line_index, line in enumerate(str(value).splitlines() or ("",)):
                paragraph = cell.text_frame.paragraphs[0] if line_index == 0 else cell.text_frame.add_paragraph()
                paragraph.line_spacing = 1.12
                run = paragraph.add_run()
                run.text = line
                style_run(run, ea_font=t.body_font, latin_font=t.latin_font, size_pt=12.5,
                          color=text_color, bold=is_bold)
    if footnote:
        footnote_y = table_y + sum(heights) + 0.28
        _text(slide, "TableFootnote", MARGIN, footnote_y, CONTENT_W, 0.34, (footnote,),
              t, 10.5, t.text_secondary)
    return table


def _badge_pill(slide, name, x, y, max_w, text, theme, preferred):
    """Render a borderless rounded-pill badge with a soft translucent accent fill."""
    color = theme.accent if preferred else theme.text_secondary
    paragraphs = _paragraphs((text,), theme, 9.5, color, bold=True)
    fit = measure_text_box(paragraphs, max_w, 0.30, line_spacing=1.0)
    if fit["width_overflow"]:
        raise ValueError(f"{name} exceeds its column width")
    pill_w = min(max_w, fit["max_line_width_in"] + 0.28)
    pill_h = 0.27
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(pill_w), Inches(pill_h))
    pill.name = name
    pill.adjustments[0] = 0.5
    pill.fill.solid()
    pill.fill.fore_color.rgb = RGBColor.from_string(color)
    set_shape_alpha(pill, 14 if not theme.dark_mode else 22)
    set_line_style(pill, None)
    pill.shadow.inherit = False
    tf = pill.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    style_run(run, ea_font=theme.body_font, latin_font=theme.latin_font, size_pt=9.5, color=color, bold=True)


def render_comparison_columns_slide(
    slide, *, title, columns, eyebrow="", takeaway="", recommended_index=None,
    theme: Optional[DeckTheme] = None,
):
    """Render two or three comparison columns with an optional recommendation."""
    t = theme or EXECUTIVE_SLATE_LIGHT
    columns = tuple(columns)
    if len(columns) not in (2, 3) or any(not column.get("title") for column in columns):
        raise ValueError("Provide two or three comparison columns, each with a title")
    if recommended_index is not None and not 0 <= recommended_index < len(columns):
        raise ValueError("recommended_index is outside the columns")
    _header(slide, t, title, eyebrow, "Comparison")
    gap, card_y = 0.35, 1.74
    max_card_bottom = 6.48 if takeaway else 6.95
    card_width = (CONTENT_W - (len(columns) - 1) * gap) / len(columns)
    tw = card_width - 0.60
    reserve_badge = recommended_index is not None or any(col.get("badge") for col in columns)
    badge_slot_h = 0.43 if reserve_badge else 0.0

    # Measure titles and subtitles across all columns so baselines stay aligned.
    col_titles, col_subs, col_items = [], [], []
    for column in columns:
        t_lines = str(column["title"]).splitlines()
        t_fit = measure_text_box(_paragraphs(t_lines, t, 20, t.text_primary, bold=True, title=True),
                                 tw, 0.95, line_spacing=1.14)
        if t_fit["overflow"]:
            raise ValueError("Comparison column title exceeds its text box.")
        col_titles.append((t_lines, min(0.95, t_fit["required_height_in"] + 0.05)))

        sub_text = column.get("subtitle") or ""
        if sub_text:
            s_fit = measure_text_box(_paragraphs((sub_text,), t, 12.5, t.text_secondary),
                                     tw, 0.80, line_spacing=1.14)
            if s_fit["overflow"]:
                raise ValueError("Comparison column subtitle exceeds its text box.")
            col_subs.append((sub_text, min(0.80, s_fit["required_height_in"] + 0.05)))
        else:
            col_subs.append(("", 0.0))

        raw_items = column.get("items", ())
        if isinstance(raw_items, str):
            raw_items = raw_items.splitlines()
        col_items.append(tuple(raw_items))

    max_title_h = max(h for _, h in col_titles)
    max_sub_h = max(h for _, h in col_subs)
    y_title = card_y + 0.28 + badge_slot_h
    y_sub = y_title + max_title_h + 0.12
    has_sub = max_sub_h > 0
    y_items = (y_sub + max_sub_h + 0.32) if has_sub else (y_title + max_title_h + 0.28)
    has_any_items = any(col_items)

    # Fit item font size uniformly across columns within available height.
    item_tw = tw - 0.18
    item_gap = 0.20
    avail_items_h = max_card_bottom - 0.34 - y_items
    item_size = 13.5
    measured_items = []
    if has_any_items:
        while True:
            col_item_heights = []
            col_total_heights = []
            overflow = False
            for items in col_items:
                heights = []
                for item in items:
                    fit = measure_text_box(_paragraphs((item,), t, item_size, t.text_primary),
                                           item_tw, avail_items_h, line_spacing=1.14)
                    if fit["overflow"]:
                        overflow = True
                        break
                    heights.append(fit["required_height_in"] + 0.03)
                if overflow:
                    break
                total_h = sum(heights) + max(0, len(heights) - 1) * item_gap
                if total_h > avail_items_h + 0.01:
                    overflow = True
                    break
                col_item_heights.append(heights)
                col_total_heights.append(total_h)
            if not overflow:
                measured_items = col_item_heights
                max_items_h = max(col_total_heights)
                break
            if item_size <= 12.0:
                raise ValueError("Comparison column items exceed card height. Shorten the copy.")
            item_size = max(item_size - 0.5, 12.0)
    else:
        measured_items = [[] for _ in columns]
        max_items_h = 0.0

    card_bottom = (y_items + max_items_h + 0.34) if has_any_items else (y_items + 0.12)
    card_bottom = min(max_card_bottom, card_bottom)

    for i, column in enumerate(columns):
        x = MARGIN + i * (card_width + gap)
        name = f"ComparisonColumn{i + 1}"
        preferred = i == recommended_index
        _panel(slide, name, x, card_y, card_width, card_bottom - card_y, t.surface,
               t.accent if preferred else t.border, 1.5 if preferred else 0.75)
        tx = x + 0.30
        badge = column.get("badge") or ("推荐方案" if preferred else "")
        if badge:
            _badge_pill(slide, f"{name}Badge", tx, card_y + 0.28, tw, badge, t, preferred)

        t_lines, t_h = col_titles[i]
        add_styled_textbox(slide, tx, y_title, tw, t_h,
                           _paragraphs(t_lines, t, 20, t.text_primary, bold=True, title=True),
                           line_spacing=1.14, name=f"{name}Title")

        sub_text, s_h = col_subs[i]
        if sub_text:
            add_styled_textbox(slide, tx, y_sub, tw, s_h,
                               _paragraphs((sub_text,), t, 12.5, t.text_secondary),
                               line_spacing=1.14, name=f"{name}Subtitle")

        items = col_items[i]
        if items:
            rule = _panel(slide, f"{name}Rule", tx, y_items - 0.18, tw, 0.008, t.border)
            set_shape_alpha(rule, 65 if not t.dark_mode else 55)
            iy = y_items
            dot_d = 0.058
            dot_color = t.accent if preferred else _tint(t.text_secondary, t.surface, 0.22)
            dot_offset = (item_size * 0.96 / 72.0 - dot_d) / 2.0
            for j, (item_text, item_h) in enumerate(zip(items, measured_items[i]), 1):
                dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(tx), Inches(iy + dot_offset),
                                             Inches(dot_d), Inches(dot_d))
                dot.name = f"{name}Dot{j}"
                dot.fill.solid()
                dot.fill.fore_color.rgb = RGBColor.from_string(dot_color)
                set_line_style(dot, None)
                dot.shadow.inherit = False
                add_styled_textbox(slide, tx + 0.17, iy, item_tw, item_h,
                                   _paragraphs((item_text,), t, item_size, t.text_primary),
                                   line_spacing=1.14, name=f"{name}Item{j}")
                iy += item_h + item_gap

    if takeaway:
        takeaway_y = card_bottom + 0.30
        _panel(slide, "ComparisonTakeawayPanel", MARGIN, takeaway_y, CONTENT_W, 0.48, t.bg_secondary)
        _text(slide, "ComparisonTakeaway", MARGIN + 0.20, takeaway_y + 0.11, CONTENT_W - 0.40, 0.30,
              (takeaway,), t, 12, t.text_primary, bold=True)


def render_closing_summary_slide(
    slide, *, headline, subtitle="", takeaways=(), contact="", mode="summary_cta",
    theme: Optional[DeckTheme] = None,
):
    """Render a numbered closing summary or a minimal Q&A slide."""
    if mode not in {"summary_cta", "minimal_qa"}:
        raise ValueError("mode must be summary_cta or minimal_qa")
    takeaways = tuple(takeaways)
    if mode == "summary_cta" and len(takeaways) > 3:
        raise ValueError("The closing summary supports up to three takeaways")
    t = theme or EXECUTIVE_SLATE_LIGHT
    _panel(slide, "ClosingBackground", 0, 0, W, H, t.bg_primary)
    if t.dark_mode:
        add_radial_glow(slide, cx=9.65, cy=3.1, diameter=8.1, core_hex=t.accent, alpha_core=12)
    if mode == "minimal_qa":
        height = _text(slide, "ClosingHeadline", MARGIN, 2.24, CONTENT_W, 1.95,
                       str(headline).splitlines() or ("",), t, 56, t.text_primary,
                       bold=True, title=True, align=PP_ALIGN.CENTER, minimum=52)
        if subtitle:
            _text(slide, "ClosingSubtitle", 2.10, 2.50 + height, 9.13, 1.20,
                  (subtitle,), t, 16, t.text_secondary, align=PP_ALIGN.CENTER)
        if contact:
            _text(slide, "ClosingContact", MARGIN, 6.44, CONTENT_W, 0.56,
                  (contact,), t, 13, t.accent, align=PP_ALIGN.CENTER)
        return

    title_width = 6.70 if takeaways else CONTENT_W
    headline_y = 2.06 if takeaways else 1.65
    height = _text(slide, "ClosingHeadline", MARGIN, headline_y, title_width, 2.30,
                   str(headline).splitlines() or ("",), t, 44, t.text_primary,
                   bold=True, title=True, minimum=40)
    if subtitle:
        _text(slide, "ClosingSubtitle", MARGIN, headline_y + height + 0.28, title_width, 1.25,
              (subtitle,), t, 17, t.text_secondary)
    y = 1.82
    for i, takeaway in enumerate(takeaways, 1):
        _text(slide, f"ClosingNumber{i}", 8.05, y + 0.02, 0.38, 0.40, (f"{i:02}",),
              t, 15, t.accent, bold=True)
        item_h = _text(slide, f"ClosingTakeaway{i}", 8.50, y, 4.13, 1.26,
                       (takeaway,), t, 16, t.text_primary, minimum=14)
        if i < len(takeaways):
            rule = _panel(slide, f"ClosingDivider{i}", 8.05, y + item_h + 0.27, 4.58, 0.008, t.border)
            set_shape_alpha(rule, 55 if t.dark_mode else 75)
            y += item_h + 0.56
        else:
            y += item_h
    if contact:
        _text(slide, "ClosingContact", MARGIN, 6.22, CONTENT_W, 0.63,
              (contact,), t, 14, t.accent, bold=True)
