"""Revision history sheet generator."""

from __future__ import annotations

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from jtcdocsgen.config import COL_WIDTH, DEFAULT_ROW_HEIGHT, MARGINS
from jtcdocsgen.models import Metadata
from jtcdocsgen.styles import (
    ALIGN_CENTER,
    ALIGN_LEFT_CENTER,
    BORDER_ALL_THIN,
    BORDER_HEADER,
    FILL_DARK_BLUE,
    FONT_BODY,
    FONT_H2,
    FONT_REVISION_HEADER,
)


def build_revision_sheet(ws: Worksheet, meta: Metadata) -> None:
    """Populate the revision history sheet."""
    ws.title = "改訂履歴"
    _setup_page(ws)

    # Uniform column widths
    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = COL_WIDTH

    # Uniform default row height
    ws.sheet_format.defaultRowHeight = DEFAULT_ROW_HEIGHT

    # Sheet title
    title_cell = ws.cell(row=1, column=1)
    title_cell.value = "改訂履歴"
    title_cell.font = FONT_H2
    title_cell.alignment = ALIGN_LEFT_CENTER

    # Table header (row 3)
    headers = ["版数", "日付", "作成者", "変更内容"]
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx)
        cell.value = header
        cell.font = FONT_REVISION_HEADER
        cell.fill = FILL_DARK_BLUE
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_HEADER

    # Revision rows
    for i, rev in enumerate(meta.revisions):
        row = 4 + i
        values = [rev.version, rev.date, rev.author, rev.description]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col_idx)
            cell.value = val
            cell.font = FONT_BODY
            cell.border = BORDER_ALL_THIN
            if col_idx <= 3:
                cell.alignment = ALIGN_CENTER
            else:
                cell.alignment = ALIGN_LEFT_CENTER

    # If no revisions, add one empty row for structure
    if not meta.revisions:
        for col_idx in range(1, 5):
            cell = ws.cell(row=4, column=col_idx)
            cell.border = BORDER_ALL_THIN


def _setup_page(ws: Worksheet) -> None:
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_margins = MARGINS
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
