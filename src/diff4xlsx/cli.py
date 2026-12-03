"""The diff4xlsx command."""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from .files import compareFiles, openFile
from .loader import LoadError
from .report import asJson, asText


def main(argv: list[str] | None = None) -> int:
    """Exit code, like other diff tools: 0 no differences, 1 differences, 2 error."""
    args = _parse(argv)
    # Older Windows terminals can't show every character. Print "?" instead of failing.
    sys.stdout.reconfigure(errors="replace")
    sys.stderr.reconfigure(errors="replace")
    try:
        return _run(args)
    except LoadError as error:
        print(f"error: {error}", file=sys.stderr)
        return 2


def _run(args) -> int:
    if args.output:  # before the work starts
        if args.output.suffix.lower() != ".xlsx":
            raise LoadError("The report name must end in .xlsx")

        if args.output.resolve() in (args.old.resolve(), args.new.resolve()):
            raise LoadError("The report can't overwrite one of the files being compared.")

    result = compareFiles(args.old, args.new, args.key)
    for note in result.notes:
        print(f"Note: {note}", file=sys.stderr)

    if args.json:
        print(asJson(result.changes))
    else:
        color = sys.stdout.isatty() and "NO_COLOR" not in os.environ
        if color and os.name == "nt":
            os.system("")  # switches on colors in the classic Windows console

        print(asText(result.changes, color, args.all))

    path = args.output
    if path:
        result.save(path)
    elif args.open and result.changes:
        path = result.saveNextToNew()

    if path:
        print(f"Comparison saved to {path}", file=sys.stderr)
        if args.open:
            try:
                openFile(path)
            except OSError as error:
                raise LoadError(f"No program is set to open {path}.") from error

    return 1 if result.changes else 0


def _path(text: str) -> Path:
    """Accept backslashes in Docker too, because Windows terminals complete paths with them."""
    if os.name != "nt" and "\\" in text and not Path(text).exists():
        text = text.replace("\\", "/")

    return Path(text)


def _parse(argv):
    from . import __version__

    parser = argparse.ArgumentParser(
        prog="diff4xlsx",
        description="Show what changed between two versions of an Excel file, including its macros.",
        epilog="Exit code: 0 no differences, 1 differences found, 2 error.",
    )
    parser.add_argument("old", type=_path,
                        help="the earlier version: any spreadsheet, CSV file or exported macro file")
    parser.add_argument("new", type=_path, help="the later version")
    parser.add_argument("-o", "--output", type=_path, metavar="FILE.xlsx",
                        help="save both versions side by side in a workbook, with every change in color")
    parser.add_argument("--open", action="store_true",
                        help="open that workbook in Excel, or whichever program opens .xlsx files")
    parser.add_argument("-k", "--key", metavar="COLUMN",
                        help='header of the column that identifies each row, such as "Employee ID" '
                             "(normally found automatically)")
    parser.add_argument("-a", "--all", action="store_true",
                        help="also list formulas whose result changed only because of other edits, "
                             "and long macros in full")
    parser.add_argument("--json", action="store_true", help="print the changes as JSON")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")

    return parser.parse_args(argv)
