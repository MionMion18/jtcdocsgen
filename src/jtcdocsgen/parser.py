"""Markdown + front matter parser."""

from __future__ import annotations

from pathlib import Path

import frontmatter
import mistune

from jtcdocsgen.models import Document, Metadata


def parse_file(path: str | Path) -> Document:
    """Parse a Markdown file with optional YAML front matter."""
    path = Path(path)
    text = path.read_text(encoding="utf-8")
    return parse_text(text, source_path=str(path))


def parse_text(text: str, source_path: str = "") -> Document:
    """Parse Markdown text with optional YAML front matter."""
    post = frontmatter.loads(text)
    metadata = Metadata.from_dict(dict(post.metadata))
    md = mistune.create_markdown(
        renderer="ast", plugins=["table", "strikethrough"]
    )
    tokens = md(post.content)
    return Document(metadata=metadata, tokens=tokens, source_path=source_path)
