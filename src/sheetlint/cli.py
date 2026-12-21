"""The command line: sheetlint FILE... [options]."""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from . import __version__, report
from .lint import Report, lint
from .model import RULES, Severity
from .workbook import DEFAULT_MAX_MB, UnreadableFile

EXIT_CLEAN, EXIT_FOUND, EXIT_UNREADABLE = 0, 1, 2

_FAIL_ON = {"error": Severity.ERROR, "warning": Severity.WARNING, "note": Severity.INFO, "never": None}


def _parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="sheetlint",
        description="Find the mistakes that make Excel workbooks give wrong numbers: formulas typed over, "
        "totals that stop short, broken references, loops, numbers stored as text and more. "
        "The workbook is only read, never changed.",
        epilog="Exit codes: 0 nothing at or above --fail-on, 1 something was found, 2 a file couldn't be read.",
    )
    p.add_argument("files", nargs="*", type=Path, metavar="FILE", help="an .xlsx or .xlsm workbook")
    p.add_argument("--format", choices=("text", "json", "html"), default="text", help="how to write the report")
    p.add_argument("-o", "--output", type=Path, help="write the report to this file instead of the screen")
    p.add_argument(
        "--fail-on",
        choices=tuple(_FAIL_ON),
        default="error",
        help="exit with 1 when something this serious or worse is found (default: error)",
    )
    p.add_argument("--skip", default="", metavar="CHECKS", help="checks to leave out, comma separated")
    p.add_argument(
        "--max-size",
        type=int,
        default=DEFAULT_MAX_MB,
        metavar="MB",
        help=f"refuse workbooks that unpack to more than this (default: {DEFAULT_MAX_MB} MB)",
    )
    p.add_argument("--checks", action="store_true", help="list the checks and exit")
    p.add_argument("--version", action="version", version=f"sheetlint {__version__}")
    return p


def _write(path: Path, content: str) -> None:
    # Write next to the target and swap it in, so a failed run never leaves half a report.
    part = path.with_name(path.name + ".part")
    part.write_text(content, encoding="utf-8", newline="\n")
    os.replace(part, path)


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    if args.checks:
        width = max(len(name) for name in RULES)
        for rule in RULES.values():
            print(f"{rule.name:<{width}}  {rule.severity.label:<7}  {rule.summary}")
        return EXIT_CLEAN
    if not args.files:
        _parser().error("give at least one workbook")
    skip = frozenset(s.strip() for s in args.skip.split(",") if s.strip())
    unknown = skip - RULES.keys()
    if unknown:
        _parser().error(f"there is no check called {', '.join(sorted(unknown))}; see --checks")
    if args.max_size < 1:
        _parser().error("--max-size must be at least 1")

    reports: list[Report] = []
    unreadable = False
    for path in args.files:
        try:
            reports.append(lint(path, skip, args.max_size))
        except UnreadableFile as e:
            print(f"sheetlint: {e}", file=sys.stderr)
            unreadable = True

    if args.format == "json":
        content = report.to_json(reports)
    elif args.format == "html":
        content = report.to_html(reports)
    else:
        colour = args.output is None and sys.stdout.isatty() and "NO_COLOR" not in os.environ
        content = report.text(reports, colour)

    if args.output is not None:
        try:
            _write(args.output, content)
        except OSError as e:
            print(f"sheetlint: can't write '{args.output}': {e.strerror or e}", file=sys.stderr)
            return EXIT_UNREADABLE
        print(f"sheetlint: wrote {args.output}", file=sys.stderr)
    elif reports:
        sys.stdout.write(content)

    if unreadable:
        return EXIT_UNREADABLE
    threshold = _FAIL_ON[args.fail_on]
    if threshold is not None and any(r.worst() is not None and r.worst() >= threshold for r in reports):
        return EXIT_FOUND
    return EXIT_CLEAN
