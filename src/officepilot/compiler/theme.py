"""Institutional editorial design tokens and 16:9 widescreen grid constants."""

from __future__ import annotations

from pptx.dml.color import RGBColor

# Canvas: 16:9 widescreen (inches)
SLIDE_WIDTH_IN = 13.333
SLIDE_HEIGHT_IN = 7.5

# Outer margins & grid geometry (inches)
MARGIN_LEFT_IN = 0.6
MARGIN_RIGHT_IN = 0.6
CONTENT_WIDTH_IN = SLIDE_WIDTH_IN - MARGIN_LEFT_IN - MARGIN_RIGHT_IN
BANNER_HEIGHT_IN = 0.28

TITLE_Y_IN = 0.35
SUBTITLE_Y_IN = 0.78
CONTENT_TOP_IN = 1.28
FOOTER_RULE_Y_IN = 7.00
FOOTER_TEXT_Y_IN = 7.08
FOOTER_HEIGHT_IN = 0.28

# Typography (cross-platform safe across PowerPoint & LibreOffice)
FONT_FAMILY = "Calibri"
FONT_TITLE_PT = 22
FONT_SUBTITLE_PT = 11
FONT_KPI_VALUE_PT = 24
FONT_KPI_LABEL_PT = 9.5
FONT_TABLE_PT = 9.5
FONT_TABLE_HEADER_PT = 9.5
FONT_BODY_PT = 10
FONT_FOOTER_PT = 7.5
FONT_BADGE_PT = 8.5

# Warm alabaster institutional palette
COLOR_CANVAS = RGBColor(0xF7, 0xF4, 0xED)  # #F7F4ED
COLOR_SURFACE = RGBColor(0xFF, 0xFF, 0xFF)  # #FFFFFF
COLOR_BORDER = RGBColor(0xDE, 0xD8, 0xCC)  # #DED8CC
COLOR_GRIDLINE = RGBColor(0xE6, 0xE1, 0xD6)  # #E6E1D6
COLOR_ROW_ALT = RGBColor(0xFA, 0xF8, 0xF3)  # subtle alternating tint

COLOR_INK = RGBColor(0x17, 0x17, 0x17)  # #171717 Deep Charcoal
COLOR_SLATE = RGBColor(0x57, 0x5E, 0x66)  # #575E66 Secondary Slate
COLOR_NAVY = RGBColor(0x1B, 0x36, 0x5D)  # #1B365D Primary Institutional Navy
COLOR_SAGE = RGBColor(0x3E, 0x6B, 0x5C)  # #3E6B5C Secondary Muted Sage/Teal
COLOR_BRASS = RGBColor(0xA6, 0x86, 0x4B)  # #A6864B Warm Brass accent

# Semantic validation status colors ONLY
COLOR_VERIFIED = RGBColor(0x1E, 0x6F, 0x4E)  # #1E6F4E
COLOR_VERIFIED_BG = RGBColor(0xE6, 0xF4, 0xEE)
COLOR_WARNING = RGBColor(0xA8, 0x64, 0x00)  # #A86400
COLOR_WARNING_BG = RGBColor(0xFE, 0xF3, 0xD6)
COLOR_BLOCKER = RGBColor(0xB4, 0x23, 0x18)  # #B42318
COLOR_BLOCKER_BG = RGBColor(0xFD, 0xEC, 0xEA)
COLOR_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# Hex strings for OOXML borders
HEX_BORDER = "DED8CC"
HEX_NAVY = "1B365D"
HEX_GRIDLINE = "E6E1D6"
