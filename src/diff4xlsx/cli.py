"""The diff4xlsx command."""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from .align import closest_sheet, find_header, header_text
from .compare import compare_workbooks
from .loader import LoadError, load_workbook
from .macros import compare_macros
from .report import as_json, as_text, write_excel
from .vba import CODE_SUFFIXES, load_code_file, load_macros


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
    if args.output:
        if args.output.suffix.lower() != ".xlsx":
            raise LoadError("The report name must end in .xlsx")
        if args.output.resolve() in (args.old.resolve(), args.new.resolve()):
            raise LoadError("The report can't overwrite one of the files being compared.")

    are_code = [path.suffix.lower() in CODE_SUFFIXES for path in (args.old, args.new)]
    if all(are_code):
        name = args.new.name
        changes = compare_macros({name: load_code_file(args.old)}, {name: load_code_file(args.new)})
    elif any(are_code):
        raise LoadError("Compare two Excel files or two macro files, not one of each.")
    elif args.old.suffix.lower() == args.new.suffix.lower() == ".xlam":
        print("Note: for add-ins, only the macros are compared.", file=sys.stderr)
        changes = compare_macros(load_macros(args.old), load_macros(args.new))
    else:
        old, new = load_workbook(args.old), load_workbook(args.new)
        if args.key and not _has_column(args.key, old, new):
            raise LoadError(f'No sheet has a column called "{args.key}".')
        _explain_limits(args, old, new)
        changes = compare_workbooks(old, new, args.key)
        changes += compare_macros(load_macros(args.old), load_macros(args.new))

    if args.json:
        print(as_json(changes))
    else:
        color = sys.stdout.isatty() and "NO_COLOR" not in os.environ
        if color and os.name == "nt":
            os.system("")  # switches on colors in the classic Windows console
        print(as_text(changes, color, args.all))

    if args.output:
        try:
            write_excel(changes, args.output, args.old.name, args.new.name)
        except PermissionError as error:
            hint = (
                "If it is open in Excel, close it and try again."
                if os.name == "nt"
                else "You may not write to that folder. In Docker, add this after --rm: "
                '--user "$(id -u):$(id -g)"'
            )
            raise LoadError(f"Can't write {args.output}. {hint}") from error
        except OSError as error:
            raise LoadError(f"Can't write {args.output}: {error.strerror}") from error
        print(f"Report saved to {args.output}", file=sys.stderr)
    return 1 if changes else 0


def _explain_limits(args, old, new) -> None:
    """Say what the file formats don't allow, so that silence isn't mistaken for "no change"."""
    files = [(args.old.name, old), (args.new.name, new)]
    for name, book in files:
        if book.kind in ("xls", "xlsb"):
            print(f"Note: the formulas in {name} can't be read, so only results are compared.", file=sys.stderr)
        elif book.is_table and any(other.has_formulas for _, other in files):
            print(f"Note: {name} has no formulas, so only results are compared.", file=sys.stderr)
    for table, book in ((old, new), (new, old)):
        if table.is_table and len(book) > 1:
            sheet = closest_sheet(next(iter(table.values())), book)
            print(f'Note: only the most similar sheet, "{sheet}", is compared.', file=sys.stderr)


def _has_column(key: str, *books) -> bool:
    wanted = " ".join(key.split()).casefold()
    return any(
        header_text(sheet, find_header(sheet), col).casefold() == wanted
        for book in books
        for sheet in book.values()
        for col in sheet.columns
    )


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
    parser.add_argument("old", type=_path, help="the earlier version: any spreadsheet, CSV file or exported macro file")
    parser.add_argument("new", type=_path, help="the later version")
    parser.add_argument("-o", "--output", type=_path, metavar="REPORT.xlsx",
                        help="also save the changes as an Excel report")
    parser.add_argument("-k", "--key", metavar="COLUMN",
                        help='header of the column that identifies each row, such as "Employee ID" '
                             "(normally found automatically)")
    parser.add_argument("-a", "--all", action="store_true",
                        help="also list formulas whose result changed only because of other edits, "
                             "and long macros in full")
    parser.add_argument("--json", action="store_true", help="print the changes as JSON")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser.parse_args(argv)
