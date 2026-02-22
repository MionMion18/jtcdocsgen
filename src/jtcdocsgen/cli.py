"""CLI entry point for jtcdocsgen."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from jtcdocsgen import __version__
from jtcdocsgen.parser import parse_file
from jtcdocsgen.renderer import ExcelRenderer


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="jtcdocsgen",
        description="Markdown to JTC-style Excel document converter",
    )
    p.add_argument("input", help="Input Markdown file")
    p.add_argument(
        "-o",
        "--output",
        help="Output Excel file (default: same name as input with .xlsx)",
    )
    p.add_argument(
        "-V", "--version", action="version", version=f"%(prog)s {__version__}"
    )
    return p


def main(argv: list[str] | None = None) -> None:
    parser = build_parser()
    args = parser.parse_args(argv)

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"Error: {input_path} not found", file=sys.stderr)
        sys.exit(1)

    output_path = Path(args.output) if args.output else input_path.with_suffix(".xlsx")

    doc = parse_file(input_path)
    renderer = ExcelRenderer()
    renderer.render(doc, output_path)

    print(f"Generated: {output_path}")
