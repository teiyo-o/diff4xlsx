"""Turn a list of changes into text for the screen, JSON or an Excel report."""

from __future__ import annotations

import json
from collections import Counter
from dataclasses import asdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .compare import LABELS, Change

RED, GREEN, YELLOW, BOLD, DIM = "31", "32", "33", "1", "2"
MAX_CODE_LINES = 12  # of one macro change on the screen
_COLORS = {"row_added": GREEN, "column_added": GREEN, "sheet_added": GREEN, "cell_filled": GREEN,
           "row_removed": RED, "column_removed": RED, "sheet_removed": RED, "cell_cleared": RED,
           "macro_added": GREEN, "macro_removed": RED}
_SIGNS = {GREEN: "+", RED: "-"}


def asText(changes: list[Change], color: bool = False, show_all: bool = False) -> str:
    def paint(text: str, code: str) -> str:
        return f"\033[{code}m{text}\033[0m" if color and text else text

    edits = [c for c in changes if not c.knock_on]
    knock_on = len(changes) - len(edits)
    if not changes:
        return "No differences found."

    lines = []
    heading = None
    for change in changes if show_all else edits:
        title = f'{"Macros in" if change.in_macro else "Sheet"} "{_oneLine(change.sheet)}"'
        if title != heading:
            heading = title
            lines += ["", paint(title, BOLD)]

        code = YELLOW if change.warning else _COLORS.get(change.kind, "")
        sign = "!" if change.warning else _SIGNS.get(code, " ")
        where = f"  ({_oneLine(change.where)})" if change.where else ""
        head = f"  {sign} {change.cell:<9} {change.label}"
        lines.append((paint(head, code) if code else head) + where)
        if change.in_macro and change.cell:
            lines += [paint(f"{'':14}{line}", RED if line[0] == "-" else GREEN)
                      for line in _codeLines(change, show_all)]
        elif detail := _beforeAfter(change):
            lines.append(f"{'':14}{detail}")

        if change.note:
            lines.append(paint(f"{'':14}{change.note}", DIM))

    lines += ["", _count(len(edits), "change") + "."]
    warnings = sum(c.warning for c in edits)
    if warnings:
        verb = "needs" if warnings == 1 else "need"
        lines.append(paint(f"{warnings} of them {verb} a closer look, marked with !", YELLOW))

    if knock_on and not show_all:
        lines.append(f"{_count(knock_on, 'formula result')} also changed because of these edits. Use --all to list them.")

    return "\n".join(lines).lstrip("\n")


def asJson(changes: list[Change]) -> str:
    rows = [{**asdict(c), "warning": c.warning} for c in changes]
    for row in rows:
        del row["spots"]  # only for drawing

    return json.dumps(rows, indent=2, ensure_ascii=False)


def writeExcel(changes: list[Change], path: Path, old_name: str, new_name: str) -> None:
    book = Workbook()
    summary = book.active
    summary.title = "Summary"
    edits = [c for c in changes if not c.knock_on]
    knock_on = [c for c in changes if c.knock_on]
    rows = [
        ("Old file", old_name),
        ("New file", new_name),
        ("Changes", len(edits)),
        ("Need a closer look", sum(c.warning for c in edits)),
        ("Recalculated results", len(knock_on)),
        (),
    ]
    rows += [(LABELS[kind], count) for kind, count in Counter(c.kind for c in edits).most_common()]
    for number, row in enumerate(rows, 1):
        for col, value in enumerate(row, 1):
            _put(summary, number, col, value)

        summary.cell(number, 1).font = Font(bold=number <= 5)
        summary.cell(number, 2).alignment = Alignment(horizontal="left")

    summary.column_dimensions["A"].width = 36
    summary.column_dimensions["B"].width = 44

    _writeChanges(book.create_sheet("Changes"), edits)
    if knock_on:
        _writeChanges(book.create_sheet("Recalculated"), knock_on)

    book.save(path)


def _writeChanges(sheet, changes: list[Change]) -> None:
    columns = [("Sheet or module", 18), ("Cell", 11), ("Where", 30), ("What changed", 32),
               ("Before", 32), ("After", 32), ("Note", 50)]
    for col, (title, width) in enumerate(columns, 1):
        cell = sheet.cell(1, col, title)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E5F")
        sheet.column_dimensions[get_column_letter(col)].width = width

    fills = {RED: "FBE3E1", GREEN: "E2F2E5"}
    for row, change in enumerate(changes, 2):
        color = "FFEBB0" if change.warning else fills.get(_COLORS.get(change.kind))
        values = (change.sheet, change.cell, change.where, change.label,
                  change.before, change.after, change.note)
        for col, value in enumerate(values, 1):
            cell = _put(sheet, row, col, value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if color:
                cell.fill = PatternFill("solid", fgColor=color)

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(changes) + 1}"


def _put(sheet, row: int, col: int, value):
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)

    cell = sheet.cell(row, col, value)
    if isinstance(value, str) and value:
        cell.data_type = "s"  # a formula from the files must be shown here, never run
        cell.quotePrefix = True

    return cell


def _codeLines(change: Change, show_all: bool) -> list[str]:
    lines = []
    for sign, code in (("-", change.before), ("+", change.after)):
        part = [f"{sign} {_oneLine(line)}" for line in code.splitlines()]
        if len(part) > MAX_CODE_LINES and not show_all:
            hidden = len(part) - MAX_CODE_LINES + 1
            part[MAX_CODE_LINES - 1 :] = [f"{sign} ... {hidden} more lines (use --all to see them)"]

        lines += part

    return lines


def _beforeAfter(change: Change) -> str:
    before, after = _oneLine(change.before), _oneLine(change.after)
    if before and after:
        return f"{before}  ->  {after}"

    return before or after


def _oneLine(text: str, limit: int = 100) -> str:
    text = " ".join(ILLEGAL_CHARACTERS_RE.sub("", text).splitlines())
    return text if len(text) <= limit else text[: limit - 3] + "..."


def _count(number: int, noun: str) -> str:
    return f"{number} {noun}{'' if number == 1 else 's'}"
