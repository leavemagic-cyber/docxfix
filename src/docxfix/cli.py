"""Command-line entry point for DocxFix."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from docxfix.formatter import (
    FormatOptions,
    PaginationOptions,
    TocOptions,
    format_document,
    scan_document,
)
from docxfix.schemes import list_schemes
from docxfix.sections import ThesisPageNumberOptions
from docxfix.tables import TableRepairOptions


def _schemes() -> list[str]:
    return ["auto", *(scheme.id for scheme in list_schemes())]


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docxfix",
        description="Repair Word layout without overwriting the original document.",
    )
    commands = parser.add_subparsers(dest="command", required=True)

    scan = commands.add_parser("scan", help="Inspect a DOCX without changing it")
    scan.add_argument("input", type=Path)
    scan.add_argument("--scheme", choices=_schemes(), default="auto")

    fix = commands.add_parser("fix", help="Write a repaired copy")
    fix.add_argument("input", type=Path)
    fix.add_argument("--output", "-o", type=Path)
    fix.add_argument("--scheme", choices=_schemes(), default="auto")
    fix.add_argument(
        "--candidate",
        action="append",
        default=None,
        help="Apply only this scan candidate id; repeat for more than one",
    )
    fix.add_argument("--toc-before", type=int, metavar="PARAGRAPH_INDEX")
    fix.add_argument("--toc-title", default="目錄")
    fix.add_argument("--toc-depth", type=int, default=5)
    fix.add_argument("--front-start", type=int, metavar="PARAGRAPH_INDEX")
    fix.add_argument("--body-start", type=int, metavar="PARAGRAPH_INDEX")
    fix.add_argument(
        "--front-format",
        choices=("lowerRoman", "upperRoman", "decimal"),
        default="lowerRoman",
    )
    fix.add_argument("--repair-tables", action="store_true")
    fix.add_argument("--repeat-header-rows", type=int, default=1)
    fix.add_argument(
        "--row-policy",
        choices=("allow_split", "keep_together", "preserve"),
        default="allow_split",
    )
    return parser


def _format_options(args: argparse.Namespace, parser: argparse.ArgumentParser) -> FormatOptions:
    if (args.front_start is None) != (args.body_start is None):
        parser.error("--front-start and --body-start must be provided together")
    toc = (
        TocOptions(args.toc_before, title=args.toc_title, depth=args.toc_depth)
        if args.toc_before is not None
        else None
    )
    pagination = (
        PaginationOptions(
            args.front_start,
            args.body_start,
            ThesisPageNumberOptions(front_format=args.front_format),
        )
        if args.front_start is not None
        else None
    )
    tables = (
        TableRepairOptions(
            repeat_header_rows=args.repeat_header_rows,
            row_policy=args.row_policy,
        )
        if args.repair_tables
        else None
    )
    candidates = frozenset(args.candidate) if args.candidate is not None else None
    return FormatOptions(
        scheme=args.scheme,
        selected_candidate_ids=candidates,
        toc=toc,
        pagination=pagination,
        tables=tables,
    )


def main(argv: list[str] | None = None) -> int:
    parser = _parser()
    args = parser.parse_args(argv)
    if args.command == "scan":
        result = scan_document(args.input, args.scheme)
    else:
        result = format_document(
            args.input,
            args.output,
            _format_options(args, parser),
        )
    print(json.dumps(result.to_dict(), ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
