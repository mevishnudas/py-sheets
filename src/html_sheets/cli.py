"""Command-line interface: ``html-sheets page.html -o tables.xlsx``."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__
from .converter import HtmlToExcel, read_tables


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="html-sheets",
        description="Convert the tables in an HTML file or URL to an Excel workbook.",
    )
    p.add_argument("source", help="HTML file path, URL, or '-' to read from stdin")
    p.add_argument("-o", "--output", help="output .xlsx path (default: <source>.xlsx)")
    p.add_argument("-t", "--table", type=int, action="append", dest="tables",
                   help="0-based index of a table to export (repeatable)")
    p.add_argument("-m", "--match", help="only export tables containing this text")
    p.add_argument("-s", "--sheet-name", action="append", dest="sheet_names",
                   help="sheet name for each exported table, in order (repeatable)")
    p.add_argument("--single-sheet", action="store_true", help="put all tables on one sheet")
    p.add_argument("--caption", action="store_true", help="write table captions as title rows")
    p.add_argument("--no-numbers", action="store_true", help="keep all values as text")
    p.add_argument("--no-style", action="store_true", help="no header styling")
    p.add_argument("--no-borders", action="store_true", help="no cell borders")
    p.add_argument("--no-colors", action="store_true",
                   help="ignore colours from inline style attributes")
    p.add_argument("--no-freeze", action="store_true", help="do not freeze header rows")
    p.add_argument("--encoding", default="utf-8", help="encoding of the input (default utf-8)")
    p.add_argument("--list", action="store_true", help="list the tables found and exit")
    p.add_argument("-V", "--version", action="version", version=f"%(prog)s {__version__}")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    source = sys.stdin.read() if args.source == "-" else args.source
    if args.source != "-" and not args.source.lower().startswith(("http://", "https://")):
        source = Path(args.source)  # never treat a file name as markup

    try:
        if args.list:
            for i, t in enumerate(read_tables(source, encoding=args.encoding)):
                label = t.caption or t.id or ""
                print(f"[{i}] {len(t.rows)} rows x {t.n_cols} cols  {label}")
            return 0

        if args.output:
            output = Path(args.output)
        elif isinstance(source, Path):
            output = source.with_suffix(".xlsx")
        else:
            output = Path("tables.xlsx")

        converter = HtmlToExcel(
            convert_numbers=not args.no_numbers,
            style_header=not args.no_style,
            borders=not args.no_borders,
            colors=not args.no_colors,
            freeze_header=not args.no_freeze,
            include_caption=args.caption,
            single_sheet=args.single_sheet,
        )
        converter.convert(source, output, tables=args.tables, match=args.match,
                          sheet_names=args.sheet_names, encoding=args.encoding)
    except (OSError, ValueError, IndexError) as exc:
        print(f"html-sheets: error: {exc}", file=sys.stderr)
        return 1

    print(f"Saved {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
