"""Turn a list of changes into text for the screen or JSON."""

from __future__ import annotations

import json
from dataclasses import asdict

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

from .compare import Change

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
