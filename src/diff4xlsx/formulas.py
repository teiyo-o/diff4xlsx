"""Decide whether two formulas mean the same thing.

Inserting a row turns =B5*C5 into =B6*C6 in every row below it. Excel did that, not
the user, so it must not be reported. References are compared by what they point at.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from functools import lru_cache

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token
from openpyxl.utils import column_index_from_string

from .align import SheetMatch

_SHEET = r"(?:(?P<sheet>'(?:[^']|'')+'|[^'!]+)!)?"
_CELLS = re.compile(
    _SHEET + r"\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)(?::\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+))?", re.I
)
_COLUMNS = re.compile(_SHEET + r"\$?(?P<c1>[A-Z]{1,3}):\$?(?P<c2>[A-Z]{1,3})", re.I)
_ROWS = re.compile(_SHEET + r"\$?(?P<r1>\d+):\$?(?P<r2>\d+)", re.I)


@dataclass(frozen=True)
class Ref:
    sheet: str | None
    rows: tuple[int, int] | None  # None means every row, as in A:A
    cols: tuple[int, int] | None
    single: bool


@lru_cache(maxsize=100_000)
def tokens(formula: str) -> tuple[tuple[str, Ref | None], ...]:
    """The formula's parts, with cell references parsed. Empty if it can't be parsed."""
    try:
        parts = Tokenizer(formula).items
    except Exception:  # unusual syntax: the caller falls back to comparing the text
        return ()

    return tuple(
        (part.value.casefold(), parseRef(part.value) if part.subtype == Token.RANGE else None)
        for part in parts
        if part.type != Token.WSPACE
    )


def parseRef(text: str) -> Ref | None:
    for pattern in (_CELLS, _COLUMNS, _ROWS):
        match = pattern.fullmatch(text)
        if not match:
            continue

        found = match.groupdict()
        sheet = found["sheet"]
        if sheet:
            if "[" in sheet:  # another workbook
                return None

            sheet = sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet

        rows = cols = None
        if found.get("r1"):
            rows = tuple(sorted((int(found["r1"]), int(found.get("r2") or found["r1"]))))

        if found.get("c1"):
            letters = found["c1"], found.get("c2") or found["c1"]
            cols = tuple(sorted(column_index_from_string(c.upper()) for c in letters))

        return Ref(sheet, rows, cols, ":" not in text)

    return None


class FormulaComparer:
    def __init__(self, sheets: dict[str, SheetMatch]):
        """`sheets` holds the match for each old sheet name."""
        self._sheets = {name.casefold(): match for name, match in sheets.items()}
        self._cache: dict = {}

    def same(self, old: str, new: str, sheet: SheetMatch) -> bool:
        old_parts, new_parts = tokens(old), tokens(new)
        if not old_parts or not new_parts:
            return old == new

        if len(old_parts) != len(new_parts):
            return False

        return all(
            self._sameRef(a, b, sheet) if a and b else a_text == b_text
            for (a_text, a), (b_text, b) in zip(old_parts, new_parts)
        )

    def _sameRef(self, old: Ref, new: Ref, current: SheetMatch) -> bool:
        cache_key = (current.old.name, old, new)
        if cache_key not in self._cache:
            self._cache[cache_key] = self._checkRef(old, new, current)

        return self._cache[cache_key]

    def _checkRef(self, old: Ref, new: Ref, current: SheetMatch) -> bool:
        if old.single != new.single:
            return False
        # Jan:Mar!B2 covers all sheets from Jan to Mar, so both ends must match.
        old_sheets = (old.sheet or current.old.name).casefold().split(":")
        new_sheets = (new.sheet or current.new.name).casefold().split(":")
        targets = [self._sheets.get(name) for name in old_sheets]
        if None in targets:  # points at a sheet that is gone
            return False

        if [match.new.name.casefold() for match in targets] != new_sheets:
            return False

        target = targets[0]
        for axis, a, b in ((target.rows, old.rows, new.rows), (target.cols, old.cols, new.cols)):
            if (a is None) != (b is None):
                return False

            if a is None:
                continue

            if old.single:
                if axis.map(a[0]) != b[0]:
                    return False
            elif not axis.sameSpan(*a, *b):
                return False

        return True
