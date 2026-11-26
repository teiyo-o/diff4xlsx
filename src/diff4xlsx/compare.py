"""Compare two loaded workbooks and describe every difference."""

from __future__ import annotations

import math
import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from typing import Any

from openpyxl.utils import get_column_letter

from .align import SheetMatch, closestSheet, headerText, matchSheet, matchSheets
from .display import looksTheSame
from .formulas import FormulaComparer, tokens
from .model import Cell, Sheet, Workbook
from .text_formats import typed

LABELS = {
    "value_changed": "Value changed",
    "cell_filled": "Cell filled in",
    "cell_cleared": "Cell cleared",
    "formula_changed": "Formula changed",
    "formula_replaced": "Formula replaced by a typed value",
    "formula_added": "Typed value replaced by a formula",
    "number_as_text": "Number turned into text",
    "text_as_number": "Text turned into a number",
    "new_error": "Now shows an error",
    "missing_from_total": "Left out of a total",
    "result_changed": "Formula result changed",
    "row_added": "Row added",
    "row_removed": "Row removed",
    "rows_reordered": "Rows reordered",
    "columns_reordered": "Columns reordered",
    "column_added": "Column added",
    "column_removed": "Column removed",
    "column_renamed": "Column renamed",
    "sheet_added": "Sheet added",
    "sheet_removed": "Sheet removed",
    "sheet_renamed": "Sheet renamed",
    "macro_added": "Macro added",
    "macro_autorun": "Macro added that can run by itself",
    "macro_removed": "Macro removed",
    "macro_changed": "Macro changed",
    "macro_code_changed": "Code outside macros changed",
    "macro_module_renamed": "Macro module renamed",
}

# Changes that are easy to miss and usually mistakes.
WARNINGS = {"formula_replaced", "number_as_text", "new_error", "missing_from_total", "macro_autorun"}

_LOOKS_NUMERIC = re.compile(r"[\s€$£]*[-+]?[\s€$£]*\d[\d.,\s]*[%€$£\s]*")


@dataclass
class Change:
    kind: str
    sheet: str  # or the module, for macros
    cell: str = ""  # address or line in the new file, or in the old one for removed things
    where: str = ""  # such as "Marketing, Mar"
    before: str = ""
    after: str = ""
    note: str = ""
    # Where to draw it: ("old" or "new" file, row, column), with None for a whole row or column
    spots: list[tuple[str, int | None, int | None]] = field(default_factory=list, repr=False, compare=False)

    @property
    def label(self) -> str:
        return LABELS[self.kind]

    @property
    def warning(self) -> bool:
        return self.kind in WARNINGS

    @property
    def in_macro(self) -> bool:
        return self.kind.startswith("macro_")

    @property
    def knock_on(self) -> bool:
        """True if nobody edited this; it only recalculated because of another change."""
        return self.kind == "result_changed"


@dataclass
class Comparison:
    changes: list[Change]
    # The old and new version of each sheet, None if there is none, and how they line up
    sheets: list[tuple[Sheet | None, Sheet | None, SheetMatch | None]]


def compareWorkbooks(
    old: dict[str, Sheet], new: dict[str, Sheet], key: str | None = None
) -> list[Change]:
    """List the changes from `old` to `new`.

    `key` names the column that identifies rows. Without it, one is picked per sheet.
    """
    return compareInDetail(old, new, key).changes


def compareInDetail(
    old: dict[str, Sheet], new: dict[str, Sheet], key: str | None = None
) -> Comparison:
    old_is_table, new_is_table = (isinstance(b, Workbook) and b.is_table for b in (old, new))
    if not all(book.reads_formulas for book in (old, new) if isinstance(book, Workbook)):
        old = {name: sheet.resultsOnly() for name, sheet in old.items()}
        new = {name: sheet.resultsOnly() for name, sheet in new.items()}

    if old_is_table != new_is_table:
        # A CSV can't tell the text "123" from the number, so neither may the other file.
        book = new if old_is_table else old
        for sheet in book.values():
            for cells in sheet.rows.values():
                for col, cell in cells.items():
                    if isinstance(cell.value, str):
                        cells[col] = Cell(typed(cell.value), None, cell.number_format)

    if old_is_table or new_is_table:
        # A CSV has no sheet names, so it is compared with the sheet it resembles most.
        if old_is_table:
            old_name = next(iter(old))
            names = {old_name: closestSheet(old[old_name], new)}
        else:
            new_name = next(iter(new))
            names = {closestSheet(new[new_name], old): new_name}

        old, new = {o: old[o] for o in names}, {n: new[n] for n in names.values()}
    else:
        names = matchSheets(old, new)

    matches = {o: matchSheet(old[o], new[n], key) for o, n in names.items()}
    if old_is_table != new_is_table:
        for match in matches.values():
            match.table_side = "old" if old_is_table else "new"

    formulas = FormulaComparer(matches)

    changes = [Change("sheet_removed", name) for name in old if name not in names]
    by_new_name = {match.new.name: match for match in matches.values()}
    sheets = []
    for name in new:
        match = by_new_name.get(name)
        sheets.append((match.old if match else None, new[name], match))
        if match is None:
            changes.append(Change("sheet_added", name))
            continue

        if match.old.name != name and not (old_is_table or new_is_table):
            changes.append(Change("sheet_renamed", name, before=match.old.name, after=name))

        changes.extend(_compareSheet(match, formulas))

    sheets += [(old[name], None, None) for name in old if name not in names]

    return Comparison(changes, sheets)


def _compareSheet(match: SheetMatch, formulas: FormulaComparer) -> list[Change]:
    old, new, rows, cols = match.old, match.new, match.rows, match.cols
    found: list[tuple[tuple, Change]] = []  # with a sort position

    def add(position, kind, cell="", **details):
        found.append((position, Change(kind, new.name, cell, **details)))

    # Columns
    renamed = {n for _, n in match.renamed_cols}
    for o, n in match.renamed_cols:
        add(
            (0, n),
            "column_renamed",
            get_column_letter(n),
            before=headerText(old, match.old_header, o),
            after=headerText(new, match.new_header, n),
            spots=[("new", match.new_header, n)],
        )

    loose_old, loose_new = set(), set()  # columns without a header: report cell by cell
    was_or_is_empty = not old.rows or not new.rows  # then the rows say it all
    for col in [] if was_or_is_empty else cols.removed:
        name = headerText(old, match.old_header, col)
        if name:
            add((0, col), "column_removed", get_column_letter(col), where=name, spots=[("old", None, col)])
        else:
            loose_old.add(col)

    for col in [] if was_or_is_empty else cols.added:
        name = headerText(new, match.new_header, col)
        if name:
            add((0, col), "column_added", get_column_letter(col), where=name, spots=[("new", None, col)])
        else:
            loose_new.add(col)

    # Rows
    for row in rows.removed:
        add(
            (1, rows.map(row - 1) or row, -1),
            "row_removed",
            f"Row {row}",
            where=_rowName(match, row, "old"),
            before=_rowSummary(old, row),
            spots=[("old", row, None)],
        )

    for row in rows.added:
        add(
            (1, row, 0),
            "row_added",
            f"Row {row}",
            where=_rowName(match, row, "new"),
            after=_rowSummary(new, row),
            spots=[("new", row, None)],
        )

    if cols.moved:
        count = f"{cols.moved} column{'s' if cols.moved > 1 else ''}"
        add((0, 0), "columns_reordered", note=f"{count} moved; cells were still compared by header")

    if rows.moved:
        count = f"{rows.moved} row{'s' if rows.moved > 1 else ''}"
        add((0, 0), "rows_reordered", note=f"{count} moved; rows were still compared one by one")

    # Cells
    for old_row, new_row in rows.pairs.items():
        old_cells, new_cells = old.rows[old_row], new.rows[new_row]
        pairs = [(c, cols.pairs[c]) for c in old_cells if c in cols.pairs]
        covered = {n for _, n in pairs}
        pairs += [(cols.reverse[n], n) for n in new_cells if n in cols.reverse and n not in covered]
        pairs += [(c, None) for c in old_cells if c in loose_old]
        pairs += [(None, c) for c in new_cells if c in loose_new]
        for old_col, new_col in pairs:
            if new_row == match.new_header and new_col in renamed:
                continue

            before, after = old_cells.get(old_col), new_cells.get(new_col)
            result = _compareCell(before, after, match, formulas)
            if result is None:
                continue

            kind, note = result
            if new_col is None:
                address, spot = f"{get_column_letter(old_col)}{old_row}", ("old", old_row, old_col)
            else:
                address, spot = f"{get_column_letter(new_col)}{new_row}", ("new", new_row, new_col)

            add(
                (1, new_row, new_col or old_col),
                kind,
                address,
                where=_cellName(match, old_row, new_row, new_col),
                before=_show(before, kind),
                after=_show(after, kind),
                note=note,
                spots=[spot],
            )

    for position, change in _missingFromTotals(match):
        found.append((position, change))

    return [change for _, change in sorted(found, key=lambda item: item[0])]


def _compareCell(
    old: Cell | None, new: Cell | None, match: SheetMatch, formulas: FormulaComparer
) -> tuple[str, str] | None:
    if old is None and new is None:
        return None

    if new is not None and _isError(new.value) and not (old and _isError(old.value)):
        return "new_error", ""

    if old is None:
        return "cell_filled", ""

    if new is None:
        return "cell_cleared", "It held a formula" if old.formula else ""

    if old.formula and new.formula:
        if not formulas.same(old.formula, new.formula, match):
            return "formula_changed", ""

        if old.value is None or new.value is None or _equal(old.value, new.value):
            return None

        return "result_changed", _difference(old.value, new.value)

    if old.formula:
        return "formula_replaced", "It will no longer update when other cells change"

    if new.formula:
        return "formula_added", ""

    if _equal(old.value, new.value):
        return None

    if match.table_side:
        cell, shown = (new, old) if match.table_side == "old" else (old, new)
        if looksTheSame(cell, shown.value):
            return None
        # A CSV holds only text, so a number isn't "turned into" text there.
        return "value_changed", _difference(old.value, new.value)

    if _isNumber(old.value) and _isNumericText(new.value):
        return "number_as_text", "Excel ignores text when it adds up a column"

    if _isNumericText(old.value) and _isNumber(new.value):
        return "text_as_number", ""

    return "value_changed", _difference(old.value, new.value)


def _missingFromTotals(match: SheetMatch) -> list[tuple[tuple, Change]]:
    """Find new rows or columns that sit right next to a total's range but outside it."""
    rows, cols, new = match.rows, match.cols, match.new
    if not rows.added and not cols.added:
        return []

    left_out: dict[tuple, list[tuple[int, int]]] = defaultdict(list)
    numbers: dict[tuple, set[tuple[int, int]]] = defaultdict(set)  # the cells that aren't counted

    def neighbours(start, end, added, formula_at):
        """Added positions touching the range, on the range's side of the formula."""
        spot = end + 1
        while spot in added and spot < formula_at:
            yield spot
            spot += 1

        spot = start - 1
        while spot in added and spot != formula_at:
            yield spot
            spot -= 1

    for row in rows.reverse:
        for col, cell in new.rows[row].items():
            if not cell.formula or ":" not in cell.formula or col not in cols.reverse:
                continue

            for _, ref in tokens(cell.formula):
                if ref is None or ref.sheet or ref.single or not ref.rows or not ref.cols:
                    continue

                if ref.cols[0] == ref.cols[1]:
                    for spot in neighbours(*ref.rows, rows.added_set, row):
                        if _isTypedNumber(new.get(spot, ref.cols[0])):
                            left_out["row", spot, row].append((row, col))
                            numbers["row", spot, row].add((spot, ref.cols[0]))
                elif ref.rows[0] == ref.rows[1]:
                    for spot in neighbours(*ref.cols, cols.added_set, col):
                        if _isTypedNumber(new.get(ref.rows[0], spot)):
                            left_out["column", spot, col].append((row, col))
                            numbers["column", spot, col].add((ref.rows[0], spot))

    found = []
    for group, cells in left_out.items():
        axis, spot, _ = group
        cells = sorted(set(cells))
        addresses = [f"{get_column_letter(c)}{r}" for r, c in cells]
        shown = ", ".join(addresses[:3]) + (f" and {len(cells) - 3} more" if len(cells) > 3 else "")
        if axis == "row":
            name, place, position = _rowName(match, spot, "new"), f"Row {spot}", (1, spot, 1)
        else:
            name = headerText(new, match.new_header, spot)
            place, position = f"Column {get_column_letter(spot)}", (0, spot)

        note = f"This new {axis} isn't counted by the formula in {shown}"
        spots = [("new", r, c) for r, c in sorted(numbers[group])]
        change = Change("missing_from_total", new.name, place, name, note=note, spots=spots)
        found.append((position, change))

    return found


# Values


def _isNumber(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _isTypedNumber(cell: Cell | None) -> bool:
    return cell is not None and not cell.formula and _isNumber(cell.value)


def _isNumericText(value: Any) -> bool:
    return isinstance(value, str) and bool(_LOOKS_NUMERIC.fullmatch(value))


def _isError(value: Any) -> bool:
    return isinstance(value, str) and value in {
        "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!",
    }


def _equal(old: Any, new: Any) -> bool:
    if _isNumber(old) and _isNumber(new):
        # Excel stores 0.1+0.2 as 0.30000000000000004; that isn't a change.
        return math.isclose(old, new, rel_tol=1e-9, abs_tol=1e-9)

    old, new = _plainTime(old), _plainTime(new)
    return type(old) is type(new) and old == new


def _plainTime(value: Any) -> Any:
    """Formats store dates and times differently. That isn't a change either."""
    if isinstance(value, time):
        return timedelta(
            hours=value.hour, minutes=value.minute, seconds=value.second, microseconds=value.microsecond
        )

    if isinstance(value, date) and not isinstance(value, datetime):
        return datetime(value.year, value.month, value.day)

    return value


def _difference(old: Any, new: Any) -> str:
    if _isNumber(old) and _isNumber(new):
        step = new - old
        text = f"{step:+,.10g}" if abs(step) >= 1e10 else f"{round(step, 6):+,}"
        text = text.removesuffix(".0")
        if old:
            text += f", {step / abs(old):+.1%}"

        return text

    if isinstance(old, str) and isinstance(new, str):
        if "".join(old.split()) == "".join(new.split()):
            return "Only the spaces differ"

        if old.casefold() == new.casefold():
            return "Only capital letters differ"

    return ""


def showValue(value: Any, number_format: str = "General") -> str:
    """Format a value roughly the way Excel displays it."""
    if value is None:
        return ""

    if isinstance(value, bool):
        return str(value).upper()

    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d" if value.time() == time() else "%Y-%m-%d %H:%M")

    if isinstance(value, date):
        return value.isoformat()

    if _isNumber(value):
        if "%" in number_format:
            return f"{round(value * 100, 6):g}%"

        rounded = round(value, 6)
        if isinstance(rounded, float) and rounded.is_integer():
            rounded = int(rounded)
        # Only group digits if Excel does, so that years and IDs stay readable.
        return f"{rounded:,}" if "," in number_format else str(rounded)

    return str(value)


def _show(cell: Cell | None, kind: str) -> str:
    if cell is None:
        return ""

    if cell.formula and kind != "result_changed":
        if _isError(cell.value):
            return f"{cell.value} from {cell.formula}"

        return cell.formula

    return showValue(cell.value, cell.number_format)


# Names


def _rowName(match: SheetMatch, row: int, side: str) -> str:
    sheet = match.old if side == "old" else match.new
    header = match.old_header if side == "old" else match.new_header
    if header is not None and row <= header:
        return ""

    names = []
    if match.key:
        cell = sheet.get(row, match.key[0 if side == "old" else 1])
        if cell is not None and not cell.formula:
            names.append(showValue(cell.value))

    if not names or not isinstance(cell.value, str) or any(ch.isdigit() for ch in names[0]):
        # An ID alone says little, so add the first bit of text, usually a name.
        for other in sheet.rows[row].values():
            if isinstance(other.value, str) and not other.formula and other.value not in names:
                names.append(other.value)
                break

    return " ".join(names)


def _cellName(match: SheetMatch, old_row: int, new_row: int, new_col: int | None) -> str:
    row = _rowName(match, new_row, "new") or _rowName(match, old_row, "old")
    column = ""
    if new_col is not None and match.new_header is not None and new_row > match.new_header:
        column = headerText(match.new, match.new_header, new_col)

    return ", ".join(part for part in (row, column) if part)


def _rowSummary(sheet: Sheet, row: int, limit: int = 6) -> str:
    values = [
        showValue(c.value, c.number_format) if c.value is not None else c.formula
        for c in sheet.rows[row].values()
    ]
    return " | ".join(values[:limit]) + (" | ..." if len(values) > limit else "")

# Compatibility with the original comparison API.
compare_workbooks = compareWorkbooks
