"""Data models for jtcdocsgen."""

from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class Revision:
    """A single revision history entry."""

    version: str
    date: str
    author: str
    description: str


@dataclass
class Metadata:
    """Document metadata extracted from YAML front matter."""

    title: str = "無題"
    doc_number: str = ""
    version: str = "1.0"
    date: str = ""
    author: str = ""
    revisions: list[Revision] = field(default_factory=list)

    @classmethod
    def from_dict(cls, data: dict) -> Metadata:
        revisions = []
        for rev in data.get("revisions", []):
            revisions.append(
                Revision(
                    version=str(rev.get("version", "")),
                    date=str(rev.get("date", "")),
                    author=str(rev.get("author", "")),
                    description=str(rev.get("description", "")),
                )
            )
        return cls(
            title=data.get("title", "無題"),
            doc_number=str(data.get("doc_number", "")),
            version=str(data.get("version", "1.0")),
            date=str(data.get("date", "")),
            author=data.get("author", ""),
            revisions=revisions,
        )


@dataclass
class Document:
    """Parsed document containing metadata and AST tokens."""

    metadata: Metadata
    tokens: list[dict]
    source_path: str = ""
