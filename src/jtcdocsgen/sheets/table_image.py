"""Render a table as a PNG image using Pillow."""

from __future__ import annotations

import tempfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


# ── Settings ───────────────────────────────────────────

FONT_SIZE = 20
CELL_PAD_X = 16
CELL_PAD_Y = 10
HEADER_BG = (217, 217, 217)  # #D9D9D9 gray
BODY_BG = (255, 255, 255)
LINE_COLOR = (0, 0, 0)
TEXT_COLOR = (0, 0, 0)
HEADER_TEXT_COLOR = (0, 0, 0)


def _get_font(bold: bool = False) -> ImageFont.FreeTypeFont:
    """Try to load a Japanese font, fall back to default."""
    candidates = [
        "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/HelveticaNeue.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    ]
    if bold:
        bold_candidates = [
            "/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc",
            "/System/Library/Fonts/Hiragino Sans GB.ttc",
        ]
        candidates = bold_candidates + candidates

    for path in candidates:
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, FONT_SIZE)
            except Exception:
                continue
    return ImageFont.load_default()


def render_table_image(
    headers: list[str],
    rows: list[list[str]],
) -> str:
    """Render table data as a PNG image. Returns path to temp file."""
    font = _get_font(bold=False)
    font_bold = _get_font(bold=True)

    num_cols = len(headers)
    all_rows = [headers] + rows

    # Measure column widths
    col_widths = [0] * num_cols
    for row_data in all_rows:
        for ci, text in enumerate(row_data):
            if ci >= num_cols:
                break
            bbox = font.getbbox(text)
            tw = bbox[2] - bbox[0]
            col_widths[ci] = max(col_widths[ci], tw + CELL_PAD_X * 2)

    # Ensure minimum width
    col_widths = [max(w, 60) for w in col_widths]

    row_height = FONT_SIZE + CELL_PAD_Y * 2
    total_w = sum(col_widths) + 1
    total_h = row_height * len(all_rows) + 1

    img = Image.new("RGB", (total_w, total_h), BODY_BG)
    draw = ImageDraw.Draw(img)

    y = 0
    for ri, row_data in enumerate(all_rows):
        is_header = ri == 0
        x = 0

        # Row background
        if is_header:
            draw.rectangle([0, y, total_w, y + row_height], fill=HEADER_BG)

        for ci in range(num_cols):
            text = row_data[ci] if ci < len(row_data) else ""
            cw = col_widths[ci]
            f = font_bold if is_header else font

            # Cell border
            draw.rectangle([x, y, x + cw, y + row_height], outline=LINE_COLOR)

            # Text
            bbox = f.getbbox(text)
            tw = bbox[2] - bbox[0]
            th = bbox[3] - bbox[1]
            tx = x + CELL_PAD_X
            ty = y + (row_height - th) // 2
            draw.text(
                (tx, ty), text,
                fill=HEADER_TEXT_COLOR if is_header else TEXT_COLOR,
                font=f,
            )
            x += cw

        y += row_height

    # Save to temp file
    tmp = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
    img.save(tmp.name)
    return tmp.name
