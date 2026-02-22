"""Content sheet generator — AST to Excel conversion core."""

from __future__ import annotations

import unicodedata
from pathlib import Path

from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.drawing.image import Image as XlImage
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.worksheet import Worksheet

from jtcdocsgen.config import (
    COL_WIDTH,
    DEFAULT_ROW_HEIGHT,
    IMAGE_MAX_HEIGHT,
    IMAGE_MAX_WIDTH,
    LINE_WIDTH_CHARS,
    MARGINS,
    ROWS_PER_PAGE,
)
from jtcdocsgen.styles import (
    ALIGN_CENTER,
    ALIGN_CODE,
    ALIGN_LEFT,
    ALIGN_LEFT_CENTER,
    BORDER_ALL_THIN,
    BORDER_HEADER,
    FILL_GRAY,
    FONT_BODY,
    FONT_CODE,
    FONT_TABLE_HEADER,
    HEADING_FONTS,
)


# ── Text wrapping ─────────────────────────────────────


def _char_width(ch: str) -> int:
    """Return display width of a character: 2 for fullwidth, 1 for halfwidth."""
    eaw = unicodedata.east_asian_width(ch)
    return 2 if eaw in ("F", "W", "A") else 1


def _display_width(text: str) -> int:
    """Return total display width of a string."""
    return sum(_char_width(c) for c in text)


def _wrap_text(text: str, width: int = LINE_WIDTH_CHARS) -> list[str]:
    """Wrap text into lines that fit within `width` half-width characters.

    Splits on existing newlines first, then wraps long lines.
    """
    result: list[str] = []
    for paragraph in text.split("\n"):
        if not paragraph:
            result.append("")
            continue
        line = ""
        line_w = 0
        for ch in paragraph:
            cw = _char_width(ch)
            if line_w + cw > width:
                result.append(line)
                line = ch
                line_w = cw
            else:
                line += ch
                line_w += cw
        if line:
            result.append(line)
    return result if result else [""]


class ContentSheetBuilder:
    """Walks AST tokens and writes rows into the content worksheet."""

    def __init__(self, ws: Worksheet, wb=None, source_dir: str = "") -> None:
        self.ws = ws
        self.wb = wb
        self.source_dir = source_dir
        self.row = 1
        self._counters: dict[int, int] = {}
        self._table_count = 0
        self._image_count = 0

    def build(self, tokens: list[dict]) -> None:
        """Render all tokens into the worksheet."""
        _setup_content_page(self.ws)
        for token in tokens:
            self._render_token(token)

    # ── Page break helper ─────────────────────────────

    def _page_break_if_needed(self, needed_rows: int) -> None:
        """Insert a page break before current row if the block would span a page boundary."""
        if self.row <= 1:
            return
        pos_in_page = (self.row - 1) % ROWS_PER_PAGE
        remaining = ROWS_PER_PAGE - pos_in_page
        if needed_rows > remaining:
            self.ws.row_breaks.append(Break(id=self.row - 1))


    # ── Dispatcher ─────────────────────────────────────

    def _render_token(self, token: dict) -> None:
        ttype = token.get("type", "")
        dispatch = {
            "heading": self._render_heading,
            "paragraph": self._render_paragraph,
            "list": self._render_list,
            "block_code": self._render_code_block,
            "block_quote": self._render_blockquote,
            "table": self._render_table,
            "thematic_break": self._render_hr,
            "blank_line": self._render_blank,
        }
        handler = dispatch.get(ttype)
        if handler:
            handler(token)

    # ── Helper: write text across multiple rows ────────

    def _write_text_rows(
        self, text: str, col: int, font=None, alignment=None,
    ) -> None:
        """Write text to column `col`, wrapping long text to rows below."""
        font = font or FONT_BODY
        alignment = alignment or ALIGN_LEFT
        lines = _wrap_text(text)
        for line in lines:
            cell = self.ws.cell(row=self.row, column=col)
            cell.value = line
            cell.font = font
            cell.alignment = alignment
            self.row += 1

    # ── Headings ───────────────────────────────────────

    def _render_heading(self, token: dict) -> None:
        level: int = token["attrs"]["level"]
        text = _extract_plain_text(token.get("children", []))
        # Heading + at least a few lines of content should fit on the page
        self._page_break_if_needed(4)

        self._counters[level] = self._counters.get(level, 0) + 1
        for lv in list(self._counters):
            if lv > level:
                del self._counters[lv]

        chapter_num = self._build_chapter_number(level)
        font = HEADING_FONTS.get(level, HEADING_FONTS[6])

        row = self.row
        num_cell = self.ws.cell(row=row, column=1)
        num_cell.value = chapter_num
        num_cell.font = font
        num_cell.alignment = ALIGN_CENTER

        cell = self.ws.cell(row=row, column=2)
        cell.value = text
        cell.font = font
        cell.alignment = ALIGN_LEFT_CENTER

        self.row += 1

    def _build_chapter_number(self, level: int) -> str:
        parts = []
        for lv in range(1, level + 1):
            parts.append(str(self._counters.get(lv, 0)))
        return ".".join(parts)

    # ── Paragraphs ─────────────────────────────────────

    def _render_paragraph(self, token: dict) -> None:
        children = token.get("children", [])

        if len(children) == 1 and children[0].get("type") == "image":
            self._render_image(children[0])
            return

        text = _extract_plain_text(children)
        self._write_text_rows(text, col=2)

    # ── Lists ──────────────────────────────────────────

    def _render_list(self, token: dict, depth: int = 0) -> None:
        ordered = token.get("attrs", {}).get("ordered", False)
        items = token.get("children", [])
        for idx, item in enumerate(items):
            self._render_list_item(item, depth, ordered, idx + 1)

    def _render_list_item(
        self, item: dict, depth: int, ordered: bool, number: int
    ) -> None:
        children = item.get("children", [])
        for child in children:
            if child.get("type") == "list":
                self._render_list(child, depth + 1)
            elif child.get("type") == "paragraph":
                text_children = child.get("children", [])
                bullet = f"{number}." if ordered else "・"
                start_col = min(2 + depth, 5)
                text = f"{bullet} {_extract_plain_text(text_children)}"
                self._write_text_rows(text, col=start_col)

    # ── Tables ─────────────────────────────────────────

    def _render_table(self, token: dict) -> None:
        children = token.get("children", [])
        head_cells: list[dict] = []
        body_rows: list[list[dict]] = []
        for child in children:
            if child.get("type") == "table_head":
                head_cells = child.get("children", [])
            elif child.get("type") == "table_body":
                for tr in child.get("children", []):
                    body_rows.append(tr.get("children", []))

        if not head_cells and not body_rows:
            return

        headers = [_extract_plain_text(td.get("children", [])) for td in head_cells]
        rows = [
            [_extract_plain_text(td.get("children", [])) for td in row_cells]
            for row_cells in body_rows
        ]

        self._table_count += 1
        sheet_name = f"表{self._table_count}"

        # 1. Create table on a separate sheet
        if self.wb:
            self._create_table_sheet(sheet_name, headers, rows)

        # 2. Estimate image rows and insert page break if needed
        try:
            from jtcdocsgen.sheets.table_image import render_table_image

            img_path = render_table_image(headers, rows)
            xl_img = XlImage(img_path)

            # Scale image to fit within the page width
            from PIL import Image as PILImage
            pil_img = PILImage.open(img_path)
            w, h = pil_img.size
            max_w = IMAGE_MAX_WIDTH
            if w > max_w:
                ratio = max_w / w
                xl_img.width = int(w * ratio)
                xl_img.height = int(h * ratio)

            img_rows = int(xl_img.height / 1.2 / 15) + 1
            # label(1行) + image rows
            self._page_break_if_needed(1 + img_rows)

            # Write table label
            label_cell = self.ws.cell(row=self.row, column=2)
            label_cell.value = sheet_name
            label_cell.font = FONT_BODY
            label_cell.alignment = ALIGN_LEFT
            self.row += 1

            self.ws.add_image(xl_img, f"B{self.row}")
            self.row += img_rows
        except Exception:
            # Fallback: write table reference text
            cell = self.ws.cell(row=self.row, column=2)
            cell.value = f"[{sheet_name} 参照]"
            cell.font = FONT_BODY
            cell.alignment = ALIGN_LEFT
            self.row += 1

    def _create_table_sheet(
        self, name: str, headers: list[str], rows: list[list[str]]
    ) -> None:
        """Create a formatted table on a separate worksheet."""
        ws = self.wb.create_sheet(title=name)

        # Header row
        for ci, h in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=ci)
            cell.value = h
            cell.font = FONT_TABLE_HEADER
            cell.fill = FILL_GRAY
            cell.border = BORDER_HEADER
            cell.alignment = ALIGN_LEFT_CENTER

        # Data rows
        for ri, row_data in enumerate(rows, start=2):
            for ci, val in enumerate(row_data, start=1):
                cell = ws.cell(row=ri, column=ci)
                cell.value = val
                cell.font = FONT_BODY
                cell.border = BORDER_ALL_THIN
                cell.alignment = ALIGN_LEFT_CENTER

        # Auto column widths
        for ci in range(1, len(headers) + 1):
            max_len = max(
                len(str(ws.cell(row=r, column=ci).value or ""))
                for r in range(1, len(rows) + 2)
            )
            ws.column_dimensions[get_column_letter(ci)].width = max(max_len * 2.5, 10)

    # ── Code blocks ────────────────────────────────────

    def _render_code_block(self, token: dict) -> None:
        raw = token.get("raw", token.get("text", ""))
        lines = raw.rstrip("\n").split("\n")
        self._page_break_if_needed(len(lines))
        for line in lines:
            cell = self.ws.cell(row=self.row, column=2)
            cell.value = line
            cell.font = FONT_CODE
            cell.alignment = ALIGN_CODE
            self.row += 1

    # ── Blockquote ─────────────────────────────────────

    def _render_blockquote(self, token: dict) -> None:
        children = token.get("children", [])
        for child in children:
            if child.get("type") == "paragraph":
                text = _extract_plain_text(child.get("children", []))
                self._write_text_rows(f"│ {text}", col=2)
            else:
                self._render_token(child)

    # ── Horizontal rule ────────────────────────────────

    def _render_hr(self, token: dict) -> None:
        self.row += 1

    # ── Blank line ─────────────────────────────────────

    def _render_blank(self, token: dict) -> None:
        self.row += 1

    # ── Images ─────────────────────────────────────────

    def _render_image(self, token: dict) -> None:
        attrs = token.get("attrs", {})
        src = attrs.get("src", attrs.get("url", token.get("src", "")))
        alt = attrs.get("alt", token.get("alt", ""))
        # alt may be in children
        if not alt:
            children = token.get("children", [])
            if children and children[0].get("type") == "text":
                alt = children[0].get("raw", "")
        if not src:
            return

        if not src.startswith(("http://", "https://")):
            img_path = Path(self.source_dir) / src if self.source_dir else Path(src)
            if not img_path.exists():
                cell = self.ws.cell(row=self.row, column=2)
                cell.value = f"[画像: {alt or src}]"
                cell.font = FONT_BODY
                cell.alignment = ALIGN_LEFT
                self.row += 1
                return
        else:
            cell = self.ws.cell(row=self.row, column=2)
            cell.value = f"[画像: {alt or src}]"
            cell.font = FONT_BODY
            cell.alignment = ALIGN_LEFT
            self.row += 1
            return

        self._image_count += 1
        fig_label = f"図{self._image_count}"

        try:
            from PIL import Image as PILImage

            pil_img = PILImage.open(str(img_path))
            w, h = pil_img.size
            ratio = min(IMAGE_MAX_WIDTH / w, IMAGE_MAX_HEIGHT / h, 1.0)
            new_w = int(w * ratio)
            new_h = int(h * ratio)

            img_rows = int(new_h / 1.2 / 15) + 1
            # label(1行) + image rows
            self._page_break_if_needed(1 + img_rows)

            # Write figure label
            label_cell = self.ws.cell(row=self.row, column=2)
            label_cell.value = fig_label
            label_cell.font = FONT_BODY
            label_cell.alignment = ALIGN_LEFT
            self.row += 1

            xl_img = XlImage(str(img_path))
            xl_img.width = new_w
            xl_img.height = new_h

            self.ws.add_image(xl_img, f"B{self.row}")
            self.row += img_rows
        except Exception:
            cell = self.ws.cell(row=self.row, column=2)
            cell.value = f"[画像: {alt or src}]"
            cell.font = FONT_BODY
            cell.alignment = ALIGN_LEFT
            self.row += 1


# ── Helper functions ───────────────────────────────────


def _setup_content_page(ws: Worksheet) -> None:
    ws.title = "本文"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_margins = MARGINS
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    ws.sheet_format.defaultRowHeight = DEFAULT_ROW_HEIGHT

    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = COL_WIDTH


def _extract_plain_text(children: list[dict]) -> str:
    """Recursively extract plain text from AST children."""
    parts: list[str] = []
    for child in children:
        ctype = child.get("type", "")
        if ctype == "text":
            parts.append(child.get("raw", child.get("text", child.get("children", ""))))
        elif ctype == "codespan":
            parts.append(child.get("raw", child.get("text", child.get("children", ""))))
        elif ctype == "link":
            parts.append(_extract_plain_text(child.get("children", [])))
        elif ctype == "image":
            parts.append(child.get("attrs", {}).get("alt", "[image]"))
        elif ctype in ("strong", "emphasis", "strikethrough"):
            parts.append(_extract_plain_text(child.get("children", [])))
        elif ctype == "softbreak":
            parts.append("\n")
        elif isinstance(child.get("children"), list):
            parts.append(_extract_plain_text(child["children"]))
        elif isinstance(child.get("raw"), str):
            parts.append(child["raw"])
    return "".join(parts)


def _build_rich_text(
    children: list[dict], prefix: str = ""
) -> str | CellRichText:
    """Build rich text from AST inline nodes."""
    has_formatting = any(
        c.get("type") in ("strong", "emphasis", "codespan", "link", "strikethrough")
        for c in children
    )
    if not has_formatting:
        for c in children:
            if isinstance(c.get("children"), list) and c["children"]:
                for gc in c["children"]:
                    if gc.get("type") in (
                        "strong", "emphasis", "codespan", "link", "strikethrough"
                    ):
                        has_formatting = True
                        break
            if has_formatting:
                break

    if not has_formatting:
        plain = _extract_plain_text(children)
        return f"{prefix}{plain}" if prefix else plain

    blocks: list[str | TextBlock] = []
    if prefix:
        blocks.append(prefix)

    _collect_inline_blocks(children, blocks)

    if not blocks:
        return prefix

    return CellRichText(*blocks)


def _collect_inline_blocks(
    children: list[dict],
    blocks: list[str | TextBlock],
    bold: bool = False,
    italic: bool = False,
    strike: bool = False,
) -> None:
    """Recursively collect TextBlock items for CellRichText."""
    for child in children:
        ctype = child.get("type", "")

        if ctype == "text":
            raw = child.get("raw", child.get("text", child.get("children", "")))
            if bold or italic or strike:
                font = InlineFont(b=bold, i=italic, strike=strike)
                blocks.append(TextBlock(font, raw))
            else:
                blocks.append(raw)

        elif ctype == "softbreak":
            blocks.append("\n")

        elif ctype == "strong":
            _collect_inline_blocks(
                child.get("children", []), blocks,
                bold=True, italic=italic, strike=strike,
            )

        elif ctype == "emphasis":
            _collect_inline_blocks(
                child.get("children", []), blocks,
                bold=bold, italic=True, strike=strike,
            )

        elif ctype == "strikethrough":
            _collect_inline_blocks(
                child.get("children", []), blocks,
                bold=bold, italic=italic, strike=True,
            )

        elif ctype == "codespan":
            raw = child.get("raw", child.get("text", child.get("children", "")))
            font = InlineFont(rFont="MS ゴシック", color="C7254E")
            blocks.append(TextBlock(font, raw))

        elif ctype == "link":
            link_text = _extract_plain_text(child.get("children", []))
            url = child.get("attrs", {}).get("url", child.get("link", ""))
            font = InlineFont(color="0563C1", u="single")
            display = link_text if link_text else url
            blocks.append(TextBlock(font, display))

        elif isinstance(child.get("children"), list):
            _collect_inline_blocks(
                child["children"], blocks,
                bold=bold, italic=italic, strike=strike,
            )
