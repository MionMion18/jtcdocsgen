"""Tests for the Markdown parser."""

from pathlib import Path

from jtcdocsgen.parser import parse_file, parse_text

FIXTURES = Path(__file__).parent / "fixtures"


def test_parse_text_basic():
    md = "# Hello\n\nWorld"
    doc = parse_text(md)
    assert doc.metadata.title == "無題"
    assert len(doc.tokens) > 0


def test_parse_frontmatter():
    md = '---\ntitle: "テスト文書"\nauthor: "太郎"\nversion: "2.0"\n---\n\n# 本文'
    doc = parse_text(md)
    assert doc.metadata.title == "テスト文書"
    assert doc.metadata.author == "太郎"
    assert doc.metadata.version == "2.0"


def test_parse_revisions():
    md = """---
title: Test
revisions:
  - version: "1.0"
    date: "2026-01-01"
    author: "A"
    description: "Initial"
  - version: "1.1"
    date: "2026-02-01"
    author: "B"
    description: "Update"
---

# Content
"""
    doc = parse_text(md)
    assert len(doc.metadata.revisions) == 2
    assert doc.metadata.revisions[0].version == "1.0"
    assert doc.metadata.revisions[1].author == "B"


def test_parse_file_sample():
    doc = parse_file(FIXTURES / "sample.md")
    assert doc.metadata.title == "サンプルシステム 基本設計書"
    assert doc.metadata.doc_number == "DOC-2026-001"
    assert len(doc.metadata.revisions) == 3
    assert len(doc.tokens) > 0


def test_ast_contains_headings():
    md = "# H1\n\n## H2\n\n### H3"
    doc = parse_text(md)
    heading_types = [t for t in doc.tokens if t.get("type") == "heading"]
    assert len(heading_types) == 3


def test_ast_contains_list():
    md = "- item1\n- item2\n  - nested"
    doc = parse_text(md)
    list_types = [t for t in doc.tokens if t.get("type") == "list"]
    assert len(list_types) >= 1


def test_ast_contains_code_block():
    md = "```python\nprint('hello')\n```"
    doc = parse_text(md)
    code_types = [t for t in doc.tokens if t.get("type") == "block_code"]
    assert len(code_types) == 1


def test_ast_contains_table():
    md = "| A | B |\n|---|---|\n| 1 | 2 |"
    doc = parse_text(md)
    table_types = [t for t in doc.tokens if t.get("type") == "table"]
    assert len(table_types) == 1
