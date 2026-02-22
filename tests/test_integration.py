"""Integration tests — parse Markdown and generate Excel."""

import tempfile
from pathlib import Path

from openpyxl import load_workbook

from jtcdocsgen.parser import parse_file, parse_text
from jtcdocsgen.renderer import ExcelRenderer

FIXTURES = Path(__file__).parent / "fixtures"


def _generate(md_text: str) -> Path:
    """Parse text and render to a temp xlsx, return path."""
    doc = parse_text(md_text)
    renderer = ExcelRenderer()
    out = Path(tempfile.mktemp(suffix=".xlsx"))
    renderer.render(doc, out)
    return out


def test_generates_xlsx():
    out = _generate("# Hello\n\nWorld")
    assert out.exists()
    assert out.stat().st_size > 0
    out.unlink()


def test_three_sheets():
    out = _generate("# Test\n\nParagraph")
    wb = load_workbook(str(out))
    assert len(wb.sheetnames) >= 3
    assert wb.sheetnames[0] == "表紙"
    assert wb.sheetnames[1] == "改訂履歴"
    assert wb.sheetnames[2] == "本文"
    wb.close()
    out.unlink()


def test_cover_sheet_title():
    md = '---\ntitle: "テスト設計書"\n---\n\n# 内容'
    out = _generate(md)
    wb = load_workbook(str(out))
    ws = wb["表紙"]
    assert ws["B10"].value == "テスト設計書"
    wb.close()
    out.unlink()


def test_revision_sheet():
    md = """---
title: Test
revisions:
  - version: "1.0"
    date: "2026-01-01"
    author: "Author"
    description: "Init"
---

# Body
"""
    out = _generate(md)
    wb = load_workbook(str(out))
    ws = wb["改訂履歴"]
    assert ws.cell(row=3, column=1).value == "版数"
    assert ws.cell(row=4, column=1).value == "1.0"
    assert ws.cell(row=4, column=3).value == "Author"
    wb.close()
    out.unlink()


def test_content_heading():
    out = _generate("# 第1章タイトル\n\n## セクション1")
    wb = load_workbook(str(out))
    ws = wb["本文"]
    # H1 should be in row 1
    assert "第1章タイトル" in str(ws.cell(row=1, column=2).value)
    wb.close()
    out.unlink()


def test_content_paragraph():
    out = _generate("# Heading\n\nこれはテスト段落です。")
    wb = load_workbook(str(out))
    ws = wb["本文"]
    # Paragraph should be in row 2, column B
    found = False
    for row in range(1, 10):
        val = ws.cell(row=row, column=2).value
        if val and "テスト段落" in str(val):
            found = True
            break
    assert found
    wb.close()
    out.unlink()


def test_content_code_block():
    md = "# Code\n\n```\nline1\nline2\n```"
    out = _generate(md)
    wb = load_workbook(str(out))
    ws = wb["本文"]
    found = False
    for row in range(1, 20):
        val = ws.cell(row=row, column=2).value
        if val and "line1" in str(val):
            found = True
            break
    assert found
    wb.close()
    out.unlink()


def test_content_table():
    md = "# Table\n\n| Name | Age |\n|------|-----|\n| Alice | 30 |"
    out = _generate(md)
    wb = load_workbook(str(out))
    # Table should be on a separate sheet
    assert "表1" in wb.sheetnames
    ws_table = wb["表1"]
    assert ws_table.cell(row=1, column=1).value == "Name"
    assert ws_table.cell(row=2, column=1).value == "Alice"
    wb.close()
    out.unlink()


def test_content_image():
    """Image file should be embedded with a figure label."""
    # Create a test image
    from PIL import Image as PILImage
    img = PILImage.new("RGB", (200, 100), (200, 200, 200))
    img_path = FIXTURES / "tmp_test_img.png"
    img.save(str(img_path))

    try:
        md = "# Images\n\n![テスト画像](tmp_test_img.png)"
        doc = parse_file(FIXTURES / "sample.md")  # need source_dir
        # Use parse_text but set source_path for image resolution
        from jtcdocsgen.parser import parse_text
        doc = parse_text(md)
        doc.source_path = str(FIXTURES / "dummy.md")

        renderer = ExcelRenderer()
        out = Path(tempfile.mktemp(suffix=".xlsx"))
        renderer.render(doc, out)

        wb = load_workbook(str(out))
        ws = wb["本文"]

        # Figure label "図1" should appear in column B
        found_label = False
        for row in range(1, 30):
            val = ws.cell(row=row, column=2).value
            if val and "図1" in str(val):
                found_label = True
                break
        assert found_label, "Figure label '図1' not found"

        # The workbook should contain an image
        assert len(ws._images) > 0, "No image embedded in content sheet"

        wb.close()
        out.unlink()
    finally:
        if img_path.exists():
            img_path.unlink()


def test_table_label():
    """Table should have a label like '表1' in the content sheet."""
    md = "# Table\n\n| Name | Age |\n|------|-----|\n| Alice | 30 |"
    out = _generate(md)
    wb = load_workbook(str(out))
    ws = wb["本文"]

    found_label = False
    for row in range(1, 30):
        val = ws.cell(row=row, column=2).value
        if val and "表1" in str(val):
            found_label = True
            break
    assert found_label, "Table label '表1' not found in content sheet"
    wb.close()
    out.unlink()


def test_sample_fixture_full():
    """Full integration test with the sample.md fixture."""
    doc = parse_file(FIXTURES / "sample.md")
    renderer = ExcelRenderer()
    out = Path(tempfile.mktemp(suffix=".xlsx"))
    renderer.render(doc, out)

    wb = load_workbook(str(out))
    assert len(wb.sheetnames) >= 3

    # Cover
    ws_cover = wb["表紙"]
    assert ws_cover["B10"].value == "サンプルシステム 基本設計書"

    # Revision
    ws_rev = wb["改訂履歴"]
    assert ws_rev.cell(row=4, column=1).value == "1.0"
    assert ws_rev.cell(row=6, column=1).value == "1.2"

    # Content has rows
    ws_content = wb["本文"]
    assert ws_content.max_row > 10

    wb.close()
    out.unlink()
