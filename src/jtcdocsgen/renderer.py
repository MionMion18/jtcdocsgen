"""Excel generation orchestrator."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook

from jtcdocsgen.models import Document
from jtcdocsgen.sheets.content import ContentSheetBuilder
from jtcdocsgen.sheets.cover import build_cover_sheet
from jtcdocsgen.sheets.revision import build_revision_sheet


class ExcelRenderer:
    """Orchestrates Excel workbook generation from a parsed Document."""

    def render(self, doc: Document, output_path: str | Path) -> None:
        output_path = Path(output_path)
        wb = Workbook()

        # Sheet 1: Cover
        ws_cover = wb.active
        build_cover_sheet(ws_cover, doc.metadata)

        # Sheet 2: Revision History
        ws_rev = wb.create_sheet()
        build_revision_sheet(ws_rev, doc.metadata)

        # Sheet 3: Content
        ws_content = wb.create_sheet()
        source_dir = str(Path(doc.source_path).parent) if doc.source_path else ""
        builder = ContentSheetBuilder(ws_content, wb=wb, source_dir=source_dir)
        builder.build(doc.tokens)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(output_path))
