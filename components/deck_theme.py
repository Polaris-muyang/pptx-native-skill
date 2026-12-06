"""
deck_theme.py — Unified Deck-Level Design Token System for PPTX Components
==========================================================================
Provides a single immutable `DeckTheme` dataclass so multiple components
(3D photo walls, Bento KPI grids, native chart insight slides, etc.) share
one cohesive background, foreground, accent palette, CJK+Latin font stack,
and title scale.

Parameter resolution precedence (enforced via `resolve_theme_value`):
    explicit call argument  ->  theme attribute  ->  component legacy default
"""

from dataclasses import dataclass
import re
from typing import Any, Optional, Tuple

from lxml import etree
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn


@dataclass(frozen=True)
class DeckTheme:
    """Unified color, typography, and scale tokens shared across a deck."""
    name: str
    dark_mode: bool = True
    # Surfaces & backgrounds
    bg_primary: str = "070B14"
    bg_secondary: str = "111827"
    surface: str = "131C2E"
    border: str = "24344F"
    # Typography colors
    text_primary: str = "F4F7FB"
    text_secondary: str = "94A3B8"
    # Accent & data palette
    accent: str = "38BDF8"
    accent_secondary: str = "FBBF24"
    chart_palette: Tuple[str, ...] = ("38BDF8", "FBBF24", "818CF8")
    # Font stacks & title scale
    title_font: str = "Noto Sans SC Bold"
    body_font: str = "Microsoft YaHei"
    latin_font: str = "Segoe UI"
    title_size_pt: float = 28.0
    hero_title_size_pt: float = 60.0


# Verified starter preset: Dark Cinematic Keynote (Obsidian + Cyan/Gold)
KEYNOTE_OBSIDIAN = DeckTheme(
    name="KeynoteObsidian",
    dark_mode=True,
    bg_primary="070B14",
    bg_secondary="10192B",
    surface="131D33",
    border="243554",
    text_primary="F4F7FB",
    text_secondary="9AA8BC",
    accent="38BDF8",
    accent_secondary="FBBF24",
    chart_palette=("38BDF8", "FBBF24", "818CF8"),
    title_font="Noto Sans SC Bold",
    body_font="Microsoft YaHei",
    latin_font="Segoe UI",
    title_size_pt=28.0,
    hero_title_size_pt=58.0,
)

EXECUTIVE_SLATE_LIGHT = DeckTheme(
    name="ExecutiveSlateLight", dark_mode=False,
    bg_primary="F8FAFC", bg_secondary="EFF4F9", surface="FFFFFF", border="D8E2EE",
    text_primary="0F172A", text_secondary="475569", accent="1D4ED8", accent_secondary="0284C7",
    chart_palette=("1D4ED8", "0284C7", "64748B", "0F766E"),
    title_font="Noto Sans SC Bold", body_font="Microsoft YaHei", latin_font="Segoe UI",
    title_size_pt=28.0, hero_title_size_pt=54.0,
)

CULTURAL_XUAN_WARM = DeckTheme(
    name="CulturalXuanWarm", dark_mode=False,
    bg_primary="F6F1E7", bg_secondary="EDE5D5", surface="FAF7F0", border="D8CEBC",
    text_primary="221E1A", text_secondary="5E564C", accent="4D7240", accent_secondary="A63A2E",
    chart_palette=("4D7240", "8C5638", "A63A2E", "6E7F68"),
    title_font="STZhongsong", body_font="STZhongsong", latin_font="Georgia",
    title_size_pt=28.0, hero_title_size_pt=56.0,
)

ACADEMIC_MINIMAL = DeckTheme(
    name="AcademicMinimal", dark_mode=False,
    bg_primary="FFFFFF", bg_secondary="F4F6F8", surface="F8FAFC", border="CBD5E1",
    text_primary="111827", text_secondary="4B5563", accent="0F766E", accent_secondary="B45309",
    chart_palette=("0F766E", "334155", "B45309", "0284C7"),
    title_font="Microsoft YaHei", body_font="Microsoft YaHei", latin_font="Georgia",
    title_size_pt=28.0, hero_title_size_pt=52.0,
)


def resolve_theme_value(explicit: Any, theme: Optional[DeckTheme], attr: str, default: Any) -> Any:
    """Resolve parameter precedence: explicit call arg -> theme.<attr> -> component default."""
    if explicit is not None:
        return explicit
    if theme is not None and hasattr(theme, attr):
        return getattr(theme, attr)
    return default


def apply_deck_theme_to_presentation(prs, theme: DeckTheme) -> None:
    """Update the primary slide master's native color and font schemes."""
    part = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
    elements = root.find(qn("a:themeElements"))
    colors = elements.find(qn("a:clrScheme"))
    fonts = elements.find(qn("a:fontScheme"))

    dark = (theme.bg_primary, theme.bg_secondary) if theme.dark_mode else (theme.text_primary, theme.text_secondary)
    light = (theme.text_primary, theme.text_secondary) if theme.dark_mode else (theme.bg_primary, theme.bg_secondary)
    accents = [theme.accent, theme.accent_secondary]
    for color in (*theme.chart_palette, theme.text_secondary, theme.border, theme.surface, theme.bg_secondary):
        if color.upper() not in {value.upper() for value in accents}:
            accents.append(color)
    accents = (accents + [theme.accent] * 6)[:6]
    palette = {
        "dk1": dark[0], "lt1": light[0], "dk2": dark[1], "lt2": light[1],
        **{f"accent{i}": color for i, color in enumerate(accents, 1)},
        "hlink": theme.accent, "folHlink": theme.accent_secondary,
    }
    for slot, color in palette.items():
        if not re.fullmatch(r"[0-9A-Fa-f]{6}", color):
            raise ValueError(f"{slot} requires a six-digit hex color, got {color!r}")
        node = colors.find(qn(f"a:{slot}"))
        node[:] = []
        etree.SubElement(node, qn("a:srgbClr"), val=color.upper())

    for slot, face in (("majorFont", theme.title_font), ("minorFont", theme.body_font)):
        family = fonts.find(qn(f"a:{slot}"))
        family.find(qn("a:latin")).set("typeface", theme.latin_font)
        family.find(qn("a:ea")).set("typeface", face)
        for supplemental in family.findall(qn("a:font")):
            if supplemental.get("script") in {"Hans", "Hant"}:
                supplemental.set("typeface", face)
    for item in (root, colors, fonts):
        item.set("name", theme.name)
    part._blob = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
