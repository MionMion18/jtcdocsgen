"""Cover sheet generator."""

from __future__ import annotations

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from jtcdocsgen.config import COL_WIDTH, DEFAULT_ROW_HEIGHT, MARGINS
from jtcdocsgen.models import Metadata
from jtcdocsgen.styles import (
    ALIGN_CENTER,
    ALIGN_LEFT_CENTER,
    ALIGN_RIGHT_CENTER,
    BORDER_ALL_THIN,
    FILL_COVER_ACCENT,
    FONT_COVER_FIELD,
    FONT_COVER_VALUE,
    FONT_TITLE,
)


def build_cover_sheet(ws: Worksheet, meta: Metadata) -> None:
    """Populate the cover sheet with document metadata."""
    ws.title = "表紙"
    _setup_page(ws)

    # Uniform column widths
    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = COL_WIDTH

    # Uniform default row height
    ws.sheet_format.defaultRowHeight = DEFAULT_ROW_HEIGHT

    # Accent bar at top
    for col in range(1, 13):
        ws.cell(row=1, column=col).fill = FILL_COVER_ACCENT
    ws.row_dimensions[1].height = 8

    # Title (row 10, column B)
    title_cell = ws.cell(row=10, column=2)
    title_cell.value = meta.title
    title_cell.font = FONT_TITLE
    title_cell.alignment = ALIGN_CENTER

    # Metadata table (rows 15-18)
    fields = [
        ("文書番号", meta.doc_number),
        ("版数", meta.version),
        ("作成日", meta.date),
        ("作成者", meta.author),
    ]

    for i, (label, value) in enumerate(fields):
        row = 15 + i
        label_cell = ws.cell(row=row, column=4)
        label_cell.value = label
        label_cell.font = FONT_COVER_FIELD
        label_cell.alignment = ALIGN_RIGHT_CENTER
        label_cell.border = BORDER_ALL_THIN

        value_cell = ws.cell(row=row, column=5)
        value_cell.value = value
        value_cell.font = FONT_COVER_VALUE
        value_cell.alignment = ALIGN_LEFT_CENTER
        value_cell.border = BORDER_ALL_THIN

    # Bottom accent bar
    for col in range(1, 13):
        ws.cell(row=25, column=col).fill = FILL_COVER_ACCENT
    ws.row_dimensions[25].height = 8


def _setup_page(ws: Worksheet) -> None:
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_margins = MARGINS
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_view.showGridLines = False
