"""JTC-style definitions: fonts, borders, fills, alignments."""

from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Side,
)

# ── Fonts ──────────────────────────────────────────────

FONT_DEFAULT = Font(name="游ゴシック", size=10)
FONT_TITLE = Font(name="游ゴシック", size=20, bold=True)
FONT_COVER_FIELD = Font(name="游ゴシック", size=12)
FONT_COVER_VALUE = Font(name="游ゴシック", size=12, bold=True)
FONT_H1 = Font(name="游ゴシック", size=10, bold=True)
FONT_H2 = Font(name="游ゴシック", size=10, bold=True)
FONT_H3 = Font(name="游ゴシック", size=10, bold=True)
FONT_H4 = Font(name="游ゴシック", size=10, bold=True)
FONT_H5 = Font(name="游ゴシック", size=10, bold=True, italic=True)
FONT_H6 = Font(name="游ゴシック", size=10, italic=True)
FONT_BODY = Font(name="游ゴシック", size=10)
FONT_CODE = Font(name="MS ゴシック", size=9)
FONT_CODE_INLINE = Font(name="MS ゴシック", size=9, color="C7254E")
FONT_TABLE_HEADER = Font(name="游ゴシック", size=10, bold=True)
FONT_LINK = Font(name="游ゴシック", size=10, color="0563C1", underline="single")
FONT_BOLD = Font(name="游ゴシック", size=10, bold=True)
FONT_ITALIC = Font(name="游ゴシック", size=10, italic=True)
FONT_BOLD_ITALIC = Font(name="游ゴシック", size=10, bold=True, italic=True)
FONT_STRIKETHROUGH = Font(name="游ゴシック", size=10, strikethrough=True)
FONT_REVISION_HEADER = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF")

# ── Fills ──────────────────────────────────────────────

FILL_GRAY = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
FILL_LIGHT_GRAY = PatternFill(
    start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"
)
FILL_CODE_BG = PatternFill(
    start_color="F5F5F5", end_color="F5F5F5", fill_type="solid"
)
FILL_DARK_BLUE = PatternFill(
    start_color="4472C4", end_color="4472C4", fill_type="solid"
)
FILL_COVER_ACCENT = PatternFill(
    start_color="4472C4", end_color="4472C4", fill_type="solid"
)

# ── Borders ────────────────────────────────────────────

_THIN = Side(style="thin")
_MEDIUM = Side(style="medium")
_HAIR = Side(style="hair")

BORDER_ALL_THIN = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
BORDER_BOTTOM_THIN = Border(bottom=_THIN)
BORDER_BOTTOM_MEDIUM = Border(bottom=_MEDIUM)
BORDER_TOP_BOTTOM_THIN = Border(top=_THIN, bottom=_THIN)
BORDER_HEADER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_MEDIUM)
BORDER_OUTLINE = Border(left=_MEDIUM, right=_MEDIUM, top=_MEDIUM, bottom=_MEDIUM)

# ── Alignments ─────────────────────────────────────────

ALIGN_CENTER = Alignment(horizontal="left", vertical="top", wrap_text=False)
ALIGN_LEFT = Alignment(horizontal="left", vertical="top", wrap_text=False)
ALIGN_LEFT_CENTER = Alignment(horizontal="left", vertical="top", wrap_text=False)
ALIGN_RIGHT_CENTER = Alignment(horizontal="right", vertical="top", wrap_text=False)
ALIGN_CODE = Alignment(horizontal="left", vertical="top", wrap_text=False)

# ── Heading fonts map ────────────────────────────────

HEADING_FONTS = {
    1: FONT_H1,
    2: FONT_H2,
    3: FONT_H3,
    4: FONT_H4,
    5: FONT_H5,
    6: FONT_H6,
}

HEADING_FILLS = {
    1: FILL_GRAY,
    2: FILL_LIGHT_GRAY,
}
