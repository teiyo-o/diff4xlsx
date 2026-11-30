"""The comparison as a workbook: the old version on the left, the new one on the right.

Rows and columns are lined up. Where one side has nothing, it is hatched. The cells hold
results instead of formulas, because formulas would point at the wrong cells here.
"""

from __future__ import annotations

import re
from bisect import bisect_left, bisect_right
from copy import copy
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.views import Pane, Selection

from .align import AxisMap, SheetMatch, findHeader
from .compare import Change, Comparison
from .model import Cell, Sheet

# How a cell can look. In a row with an edit, the row is light and the edited cell strong.
OLD_ROW, OLD_CELL, REMOVED = "old row", "old cell", "removed"
NEW_ROW, NEW_CELL, ADDED = "new row", "new cell", "added"
CHECK, RECALCULATED, NOTHING = "check", "recalculated", "nothing"
FILLS = {
    OLD_ROW: "FDEEEC", OLD_CELL: "F5A9A2", REMOVED: "FAD1CD",
    NEW_ROW: "EBF8EE", NEW_CELL: "8FDCA3", ADDED: "C6EFD0",
    CHECK: "FFB866", RECALCULATED: "D5E8F7",
}
_LEGEND = {REMOVED: "Removed", OLD_CELL: "Before", NEW_CELL: "After", ADDED: "Added", CHECK: "Check this",
           RECALCULATED: "Recalculated"}
_INK, _BAND, _MUTED, _GUTTER = "1F2A30", "1F4E5F", "6B7780", "F1F4F5"

LIST_NAME = "diff4xlsx_changes"  # the Excel add-in looks for these two names
CORNER_NAME = "diff4xlsx_corner"  # the first cell of the new version below the header
TOP = 2  # rows above each sheet, with the file name and the column letters
CONTEXT = 3  # unchanged rows to keep around a change if the others are left out
MAX_CELLS = 200_000  # on a sheet; above it, unchanged rows are left out
MAX_WIDTH = 8_000  # columns, since Excel has 16,384 for both sides together
MAX_FILL = 200  # columns to color in a changed row
MAX_NOTES = 5_000  # Excel gets slow with more
MAX_LINKS = 20_000  # and refuses more than 65,530 on a sheet
MAX_TEXT = 32_000  # Excel allows 32,767 characters in a cell


def writeSideBySide(
    comparison: Comparison, path: Path, old_name: str, new_name: str, notes: list[str] | None = None
) -> None:
    """Save the comparison, with a list of all changes in front."""
    book = Workbook()
    front = book.active
    front.title = _freeName(book, "Changes", [s.name for pair in comparison.sheets for s in pair[:2] if s])
    styles, notes = _Styles(), list(notes or [])
    by_sheet: dict[str, list[Change]] = {}
    for change in comparison.changes:
        if not change.in_macro:
            by_sheet.setdefault(change.sheet, []).append(change)

    views: dict[str, _View] = {}
    unchanged = []
    for old, new, match in comparison.sheets:
        name = (new or old).name
        if name not in by_sheet:
            unchanged.append(name)
            continue

        sheet = book.create_sheet(_freeName(book, name))
        source = (new or old).source
        if source is not None and source.parent.loaded_theme:
            book.loaded_theme = source.parent.loaded_theme

        views[name] = _View(sheet, old, new, match, by_sheet[name], styles, (old_name, new_name))

    if unchanged and views:
        names = ", ".join(unchanged[:5]) + (f" and {len(unchanged) - 5} more" if len(unchanged) > 5 else "")
        notes.append(f"Without changes and left out here: {names}.")

    _writeList(front, comparison.changes, views, old_name, new_name, notes)
    book.active = next(iter(views.values())).sheet if views else front
    for sheet in book.worksheets:
        sheet.sheet_view.tabSelected = sheet is book.active
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 0
        sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

    book.save(path)


# Lining up


class _Places:
    """Lines up both versions: positions in a list that has the removed rows (or columns) too."""

    def __init__(self, axis: AxisMap | None):
        self._axis = axis
        self._anchors: list[int] = []
        self.removed: dict[int, int] = {}
        if axis is None:
            return

        kept, used = sorted(axis.pairs), sorted(axis.reverse.keys() | axis.added_set)
        anchored = []
        for count, old in enumerate(axis.removed):
            # Right below whatever was above it, together with the empty rows in between.
            index = bisect_right(kept, old) - 1
            above, start = (kept[index], axis.pairs[kept[index]]) if index >= 0 else (0, 0)
            others = count - bisect_left(axis.removed, above)
            following = bisect_right(used, start)
            limit = used[following] - 1 if following < len(used) else None
            anchor = start + old - above - 1 - others
            anchored.append((anchor if limit is None else min(anchor, limit), old))

        anchored.sort()
        self._anchors = [anchor for anchor, _ in anchored]
        self.removed = {old: anchor + index + 1 for index, (anchor, old) in enumerate(anchored)}

    def new(self, position: int) -> int:
        return position + bisect_left(self._anchors, position)

    def old(self, position: int) -> int:
        if self._axis is None:
            return position

        if position in self.removed:
            return self.removed[position]

        return self.new(self._axis.map(position))


def _linedUp(place, used, taken=()) -> dict[int, int]:
    """Position in the file by position in the view, also for the empty ones in between."""
    found = {place(p): p for p in used}
    used = set(used)
    for p in range(1, max(used, default=0) + 1):
        if p not in used and (spot := place(p)) not in found and spot not in taken:
            found[spot] = p

    return found


# One sheet


class _Half:
    """One version of a sheet."""

    def __init__(self, origin: Sheet | None, rows: dict[int, int], cols: dict[int, int], header: int | None):
        self.origin, self.rows, self.cols, self.header = origin, rows, cols, header
        self.source = origin.source if origin else None
        self.offset = 0  # its column of row numbers; the cells come after it
        self.view_cols = {c: spot for spot, c in cols.items()}
        self.styled: dict[int, list[int]] = {}  # columns by row, also of empty cells with borders
        if self.source is not None:
            last = max(cols.values(), default=0)
            for r, c in self.source._cells:
                if c <= last:
                    self.styled.setdefault(r, []).append(c)

    def cell(self, row: int | None, col: int | None) -> Cell | None:
        return self.origin.get(row, col) if self.origin and row and col else None


class _View:
    def __init__(self, sheet, old: Sheet | None, new: Sheet | None, match: SheetMatch | None,
                 changes: list[Change], styles: _Styles, names: tuple[str, str]):
        self.sheet, self.styles = sheet, styles
        self._rows, self._cols = _Places(match.rows if match else None), _Places(match.cols if match else None)
        rows, cols = self._rows, self._cols

        self.added = {rows.new(r) for r in (match.rows.added if match else new.rows if new else ())}
        self.removed = {rows.old(r) for r in (match.rows.removed if match else old.rows if old else ())}
        self.added_cols, self.removed_cols = set(), set()
        if match and old.rows and new.rows:
            self.added_cols = {cols.new(c) for c in match.cols.added}
            self.removed_cols = {cols.old(c) for c in match.cols.removed}

        headers = (match.old_header, match.new_header) if match else (findHeader(old) if old else None,
                                                                      findHeader(new) if new else None)
        self.left = _Half(old, _linedUp(rows.old, old.rows if old else (), self.added),
                          _linedUp(cols.old, old.columns if old else (), self.added_cols), headers[0])
        self.right = _Half(new, _linedUp(rows.new, new.rows if new else ()),
                           _linedUp(cols.new, new.columns if new else ()), headers[1])
        spots = [place(h) for place, h in ((rows.new, headers[1]), (rows.old, headers[0])) if h]
        self.header = spots[0] if spots else None
        self.filled = {rows.old(r) for r in (old.rows if old else ())} | {rows.new(r) for r in (new.rows if new else ())}
        self.last_row = max(self.left.rows.keys() | self.right.rows.keys(), default=1)
        self.width = min(max(self.left.cols.keys() | self.right.cols.keys(), default=1), MAX_WIDTH)
        self.left.offset, self.right.offset = 1, self.width + 2

        self.marks: dict[tuple[int, int], str] = {}
        self.edited, self.touched = set(self.added | self.removed), set(self.added | self.removed)
        self._note_texts: dict[tuple[int, int], list[str]] = {}
        self._read(changes)
        self.top_rows = self.header if self.header and self.header <= 8 else 0
        self._fold()
        self._draw(names)
        self._layOut()
        self._finish(changes)

    # What changed

    def _spot(self, side: str, row: int | None, col: int | None) -> tuple[int | None, int | None]:
        rows, cols = (self._rows.new, self._cols.new) if side == "new" else (self._rows.old, self._cols.old)
        return row and rows(row), col and cols(col)

    def _read(self, changes: list[Change]) -> None:
        for change in sorted(changes, key=lambda c: (not c.warning, c.knock_on)):  # the first one counts
            for side, row, col in change.spots:
                row, col = self._spot(side, row, col)
                if row is None:
                    continue

                self.touched.add(row)
                if not change.knock_on:
                    self.edited.add(row)

                if col is None:
                    continue

                mark = CHECK if change.warning else RECALCULATED if change.knock_on else NEW_CELL
                self.marks.setdefault((row, col), mark)
                if _needsNote(change):
                    self._note_texts.setdefault((row, col), []).append(_note(change))

    def _fold(self) -> None:
        """Choose the rows to show. Unchanged ones can be hidden, or are left out if there are too many."""
        near = {r for row in self.touched for r in range(row - CONTEXT, row + CONTEXT + 1)}
        near |= set(range(1, self.top_rows + 1))
        sizes: dict[int, int] = {}
        for half in (self.left, self.right):
            for spot, row in half.rows.items():
                sizes[spot] = sizes.get(spot, 0) + (len(half.origin.rows.get(row, ())) if half.origin else 0)

        shown = range(1, self.last_row + 1)
        if sum(sizes.values()) > MAX_CELLS:
            shown, room = [], MAX_CELLS
            for row in sorted(near) if self.touched else range(1, self.last_row + 1):
                if 1 <= row <= self.last_row and room > 0:
                    shown.append(row)
                    room -= sizes.get(row, 0)
        # What the add-in's button hides: all but the header and the changes
        self.quiet = set(shown) - self.touched - set(range(1, self.top_rows + 1)) - {self.header} if self.touched else set()
        self.row_of: dict[int, int] = {}  # row in the sheet by row in the view
        self.gaps: list[tuple[int, int]] = []  # row in the sheet, number of rows left out
        target, previous = TOP, 0
        for row in shown:
            if row > previous + 1:
                target += 1
                self.gaps.append((target, row - previous - 1))

            target += 1
            self.row_of[row] = target
            previous = row

        if previous < self.last_row:
            target += 1
            self.gaps.append((target, self.last_row - previous))

        self.end = target

    # Drawing

    def _look(self, is_left: bool, row: int, col: int, empty: bool) -> str:
        gone_rows, gone_cols = (self.added, self.added_cols) if is_left else (self.removed, self.removed_cols)
        if row in gone_rows or col in gone_cols:
            return NOTHING

        mark = self.marks.get((row, col))
        if mark == RECALCULATED or (mark == CHECK and not is_left):
            return mark

        if mark and not empty:
            return OLD_CELL if is_left else NEW_CELL

        if is_left:
            return REMOVED if row in self.removed or col in self.removed_cols else OLD_ROW if row in self.edited else ""

        return ADDED if row in self.added or col in self.added_cols else NEW_ROW if row in self.edited else ""

    def _draw(self, names: tuple[str, str]) -> None:
        fill = min(self.width, MAX_FILL)
        self.title_length = 0
        partial = {c for c in self.added_cols | self.removed_cols if c <= self.width}
        for half, name in ((self.left, names[0]), (self.right, names[1])):
            is_left = half is self.left
            other = self.right if is_left else self.left
            title = f"{'Old' if is_left else 'New'}:  {name}"
            if half.origin is None:
                title += "  (doesn't have this sheet)"
            elif other.origin and other.origin.name != half.origin.name != Path(name).stem:
                title += f"  ({half.origin.name})"

            for col in range(self.width + 1):
                self.styles.chrome(self.sheet.cell(1, half.offset + col), "title", not is_left and not col)
                letters = self.sheet.cell(2, half.offset + col)
                if col in half.cols:
                    letters.value = get_column_letter(half.cols[col])

                self.styles.chrome(letters, "letters", not is_left and not col)

            put(self.sheet, 1, half.offset + 1, title)
            self.title_length = max(self.title_length, len(title))

            for row, target in self.row_of.items():
                number = half.rows.get(row)
                spots = set()
                if number:
                    spots = {half.view_cols[c] for c in half.origin.rows.get(number, ())}
                    spots |= {half.view_cols[c] for c in half.styled.get(number, ()) if c in half.view_cols}

                if row in self.edited:
                    spots |= set(range(1, fill + 1))

                if row in self.filled and row >= (self.header or 1):
                    spots |= partial

                for col in spots:
                    if col <= self.width:
                        self._put(half, target, half.offset + col, number, half.cols.get(col),
                                  self._look(is_left, row, col, half.cell(number, half.cols.get(col)) is None))

                gutter = self.sheet.cell(target, half.offset, number)
                look = "number"
                if row in self.edited:
                    present = row not in (self.added if is_left else self.removed)
                    look = ("old number" if is_left else "new number") if present else "no number"

                self.styles.chrome(gutter, look, not is_left)

            for target, count in self.gaps:
                for col in range(fill + 1):
                    self.styles.chrome(self.sheet.cell(target, half.offset + col), "gap", not is_left and not col)

                self.sheet.cell(target, half.offset + 1).value = f"{count:,} more rows, not shown"

        for number, ((row, col), texts) in enumerate(self._note_texts.items()):
            if number < MAX_NOTES and row in self.row_of and col <= self.width:
                empty = self.right.cell(self.right.rows.get(row), self.right.cols.get(col)) is None
                half = self.left if empty else self.right
                text = "\n\n".join(texts)
                comment = Comment(text, "diff4xlsx", width=300, height=_noteHeight(text))
                self.sheet.cell(self.row_of[row], half.offset + col).comment = comment

    def _put(self, half: _Half, target_row: int, target_col: int, r: int | None, c: int | None, look: str) -> None:
        cell, styled, value = half.cell(r, c), None, None
        if look != NOTHING and half.source is not None and r and c:
            styled = half.source._cells.get((r, c))

        if cell is not None:
            # A comparison with a CSV turns "00815" into a number, so ask the file itself.
            value = cell.value if styled is None or styled.value is None else styled.value
            if value is None:
                value = cell.formula  # its result was never saved

        target = put(self.sheet, target_row, target_col, value)
        self.styles.apply(target, styled, cell, look, half.source is None and r is not None and r == half.header)

    # Layout

    def _layOut(self) -> None:
        widths, hidden = {}, {}
        heights: dict[int, float] = {}
        default = 0.0
        for half in (self.left, self.right):  # the new version has the last word
            if half.origin is None:
                continue

            if half.source is None:
                for c, width in _fittingWidths(half.origin).items():
                    spot = half.view_cols[c]
                    widths[spot] = max(widths.get(spot, 0), width)
                    hidden[spot] = False

                continue

            shape = half.source.sheet_format
            default = max(default, shape.defaultColWidth or (shape.baseColWidth or 8) + 1.14)
            self.sheet.sheet_view.showGridLines = half.source.sheet_view.showGridLines
            for dimension in list(half.source.column_dimensions.values()):
                first = dimension.min or 1
                for c in range(first, min(dimension.max or first, max(half.view_cols, default=0)) + 1):
                    if (spot := half.view_cols.get(c)) is not None:
                        hidden[spot] = bool(dimension.hidden)
                        if dimension.width:
                            widths[spot] = max(widths.get(spot, 0), dimension.width)

            for spot, r in half.rows.items():
                if spot in self.row_of and (dimension := half.source.row_dimensions.get(r)) is not None:
                    if dimension.height:
                        heights[spot] = max(heights.get(spot, 0), dimension.height)
                    # A hidden change would be missed.
                    self.sheet.row_dimensions[self.row_of[spot]].hidden = bool(dimension.hidden) and spot not in self.edited

            self._merge(half)

        changed = {c for (r, c), mark in self.marks.items() if mark != RECALCULATED} | self.added_cols | self.removed_cols
        gutter = max(len(str(self.last_row)) + 3, 6)
        shown = [spot for spot in range(1, self.width + 1) if spot in changed or not hidden.get(spot)]
        narrow = self.title_length * 1.2 - sum(widths.get(spot) or default or 9.14 for spot in shown)
        extra = max(narrow, 0) / max(len(shown), 1)  # so that the file names fit
        self.block = gutter + 0.0  # its width in characters
        for half in (self.left, self.right):
            self.sheet.column_dimensions[get_column_letter(half.offset)].width = gutter

        for spot in range(1, self.width + 1):
            width = (widths.get(spot) or default or 9.14) + extra
            is_hidden = hidden.get(spot, False) and spot not in changed
            self.block += 0 if is_hidden else width
            for half in (self.left, self.right):
                dimension = self.sheet.column_dimensions[get_column_letter(half.offset + spot)]
                dimension.width, dimension.hidden = width, is_hidden

        for spot, height in heights.items():
            self.sheet.row_dimensions[self.row_of[spot]].height = height

        self.sheet.row_dimensions[1].height = 22
        for row in self.quiet:
            self.sheet.row_dimensions[self.row_of[row]].outlineLevel = 1

        if self.quiet:
            self.sheet.sheet_format.outlineLevelRow = 1

    def _merge(self, half: _Half) -> None:
        view_rows = {r: spot for spot, r in half.rows.items()}
        for area in list(half.source.merged_cells.ranges):
            rows = [view_rows.get(area.min_row), view_rows.get(area.max_row)]
            cols = [half.view_cols.get(area.min_col), half.view_cols.get(area.max_col)]
            if None in rows or not all(r in self.row_of for r in rows) or cols[0] is None:
                continue

            if cols[1] is None:  # merged beyond the last filled column
                cols[1] = min(cols[0] + area.max_col - area.min_col, self.width)

            top, bottom = (self.row_of[r] for r in rows)
            # Not if something was put in between, or if a marked cell would disappear in it.
            if bottom - top != area.max_row - area.min_row or cols[1] - cols[0] > area.max_col - area.min_col:
                continue

            if any((r, c) in self.marks and (r, c) != (rows[0], cols[0])
                   for r in range(rows[0], min(rows[1], rows[0] + 200) + 1) for c in range(cols[0], cols[1] + 1)):
                continue

            if (top, cols[0]) != (bottom, cols[1]):
                self.sheet.merge_cells(start_row=top, end_row=bottom,
                                       start_column=half.offset + cols[0], end_column=half.offset + cols[1])

    def _finish(self, changes: list[Change]) -> None:
        sheet, view = self.sheet, self.sheet.sheet_view
        edits = [c for c in changes if not c.knock_on]
        if edits:
            kinds = {c.kind for c in edits}
            tab = CHECK if any(c.warning for c in edits) else ADDED if kinds == {"sheet_added"} else \
                REMOVED if kinds == {"sheet_removed"} else NEW_CELL
            sheet.sheet_properties.tabColor = FILLS[tab]

        view.showRowColHeaders = False  # the sheet shows the row numbers and letters of the files
        first_row = TOP + self.top_rows + 1
        corner = f"${get_column_letter(self.right.offset)}${first_row}"
        sheet.defined_names[CORNER_NAME] = DefinedName(
            CORNER_NAME, attr_text=f"{quote_sheetname(sheet.title)}!{corner}", hidden=True)

        # For a window of 1,300 points. The add-in adjusts this to the real one.
        start = min((self.row_of[r] for r in self.edited if r in self.row_of), default=first_row)
        scrolled = f"{max(first_row, start - 8)}" if start > 30 else f"{first_row}"
        points = self.block * 5.4
        if points * 2 <= 1300 / 0.7:
            sheet.freeze_panes = f"A{first_row}"
            view.pane.topLeftCell = f"A{scrolled}"
            view.zoomScale = min(100, int(1300 / (points * 2) * 100))
        else:
            above = sum(sheet.row_dimensions[r].height or 15 for r in range(1, first_row))
            view.pane = Pane(xSplit=650 * 20, ySplit=above * 20, state="split", activePane="bottomRight",
                             topLeftCell=f"{get_column_letter(self.right.offset)}{scrolled}")
            view.selection = [Selection(pane=p) for p in ("topRight", "bottomLeft", "bottomRight")]

        for selection in view.selection:
            selection.activeCell = selection.sqref = f"{get_column_letter(self.right.offset + 1)}{start}"

    # For the list

    @property
    def title(self) -> str:
        return self.sheet.title

    def place(self, change: Change) -> tuple[int, int, int, int] | None:
        """First and last row and column of a change in the sheet."""
        if not change.spots:
            return None

        side = change.spots[0][0]
        row, col = self._spot(*change.spots[0])
        if (row is not None and row not in self.row_of) or (col or 1) > self.width:
            return None

        offset = (self.right if side == "new" else self.left).offset
        rows = (TOP + (self.header or 1), self.end) if row is None else (self.row_of[row],) * 2
        cols = (offset + 1, offset + min(self.width, MAX_FILL)) if col is None else (offset + col,) * 2

        return rows[0], cols[0], rows[1], cols[1]


def _fittingWidths(origin: Sheet) -> dict[int, int]:
    """Files such as CSV have no column widths."""
    widths: dict[int, int] = {}
    for cells in list(origin.rows.values())[:2_000]:
        for c, cell in cells.items():
            length = 10 if isinstance(cell.value, date) else len(str(cell.value or ""))
            widths[c] = max(widths.get(c, 0), length)

    return {c: min(max(width, 6), 45) + 3 for c, width in widths.items()}


# Looks


class _Styles:
    """The original formatting, except that only changes have colored backgrounds."""

    def __init__(self):
        self._cache: dict = {}
        self._themes: dict[int, list[str]] = {}

    def chrome(self, target, kind: str, divider: bool) -> None:
        """Everything around the cells: the file names, column letters and row numbers."""
        key = (kind, divider)
        if key not in self._cache:
            color, fill, bold = {
                "title": ("FFFFFF", _BAND, True), "letters": (_MUTED, "E3E9EB", False),
                "number": (_MUTED, _GUTTER, False), "no number": (_MUTED, None, False),
                "old number": ("9B2C22", FILLS[OLD_CELL], True), "new number": ("1B6B34", FILLS[NEW_CELL], True),
                "gap": (_MUTED, "E3E9EB", False),
            }[kind]
            target.font = Font(name="Calibri", size=12 if kind == "title" else 10, bold=bold, color=color)
            target.fill = PatternFill("solid", fgColor=fill) if fill else _hatch()
            across = "center" if kind == "letters" else "right" if "number" in kind else "left"
            target.alignment = Alignment(horizontal=across, vertical="center")
            target.number_format = {"old number": '0" \u2212"', "new number": '0" +"', "number": '0"  "'}.get(kind, "General")
            if divider:
                target.border = Border(left=Side("medium", color=_BAND))

            self._cache[key] = copy(target._style)
        else:
            target._style = copy(self._cache[key])

    def apply(self, target, styled, cell: Cell | None, look: str, header: bool) -> None:
        number_format = (cell.number_format if cell else "") or "General"
        if styled is None:
            is_day = isinstance(target.value, datetime) and not (target.value.hour or target.value.minute)
            if number_format == "General" and target.is_date:
                number_format = "yyyy-mm-dd" if is_day else target.number_format

            key = (None, number_format, look, header)
        else:
            key = (id(styled.parent.parent), styled.style_id, look, header)

        if key not in self._cache:
            self._build(target, styled, number_format, look, header)
            self._cache[key] = copy(target._style)
        else:
            target._style = copy(self._cache[key])

    def _build(self, target, styled, number_format: str, look: str, header: bool) -> None:
        if look == NOTHING:
            target.fill = _hatch()
            return

        font = Font(name="Calibri", size=11, bold=header)
        target.number_format = number_format
        if styled is not None:
            font = copy(styled.font)
            target.border, target.alignment = copy(styled.border), copy(styled.alignment)
            target.number_format = styled.number_format

        if look:
            font.color = _INK
            if look in (CHECK, OLD_CELL, NEW_CELL):
                font.bold = True

            target.fill = PatternFill("solid", fgColor=FILLS[look])
        elif styled is not None and (grey := self._grey(styled)):
            target.fill = PatternFill("solid", fgColor=grey)
        else:
            target.fill = PatternFill()

        target.font = font

    def _grey(self, styled) -> str | None:
        """The background in black and white, so that a green row can't look like an added one."""
        fill = styled.fill
        if getattr(fill, "fill_type", None) != "solid":
            return None

        rgb = self._rgb(fill.fgColor, styled.parent.parent)
        if rgb is None:
            return None

        red, green, blue = (int(rgb[i : i + 2], 16) for i in (0, 2, 4))
        light = round(0.299 * red + 0.587 * green + 0.114 * blue)

        return None if light >= 250 else f"{light:02X}" * 3

    def _rgb(self, color, book) -> str | None:
        rgb = None
        if color.type == "rgb" and isinstance(color.rgb, str):
            rgb = color.rgb[-6:]
        elif color.type == "indexed" and color.indexed < len(COLOR_INDEX):
            rgb = COLOR_INDEX[color.indexed][-6:]
        elif color.type == "theme":
            if id(book) not in self._themes:
                self._themes[id(book)] = _themeColors(book.loaded_theme)

            theme = self._themes[id(book)]
            rgb = theme[color.theme] if color.theme < len(theme) else None

        if rgb is None or not re.fullmatch("[0-9A-Fa-f]{6}", rgb):
            return None

        if tint := color.tint or 0:
            parts = (int(rgb[i : i + 2], 16) for i in (0, 2, 4))
            parts = (p * (1 + tint) if tint < 0 else p + (255 - p) * tint for p in parts)
            rgb = "".join(f"{min(255, max(0, round(p))):02X}" for p in parts)

        return rgb


def _hatch() -> PatternFill:
    return PatternFill("lightUp", fgColor="B9C3C8", bgColor="F7F9F9")


def _themeColors(theme) -> list[str]:
    text = theme.decode("utf-8", "replace") if isinstance(theme, bytes) else theme or ""
    found = {}
    for name in ("lt1", "dk1", "lt2", "dk2", *(f"accent{i}" for i in range(1, 7)), "hlink", "folHlink"):
        match = re.search(rf"<a:{name}>\s*<a:s(?:rgb|ys)Clr[^>]*?(?:lastClr|val)=\"([0-9A-Fa-f]{{6}})\"", text)
        found[name] = match[1] if match else {"lt1": "FFFFFF", "dk1": "000000"}.get(name, "")

    return list(found.values())


def put(sheet, row: int, col: int, value):
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
        if len(value) > MAX_TEXT:
            value = value[:MAX_TEXT] + "..."

    cell = sheet.cell(row, col)
    cell.value = value
    if cell.data_type == "f":
        cell.data_type = "s"  # a formula from the files must be shown here, never run

    return cell


# Texts


def _needsNote(change: Change) -> bool:
    """True if the two cells next to each other don't already say it all."""
    return not change.knock_on and (
        change.warning or change.before.startswith("=") or change.after.startswith("=") or change.note.startswith("Only ")
    )


def _note(change: Change) -> str:
    lines = [change.label]
    if change.before:
        lines.append(f"Was: {_short(change.before)}")

    if change.after:
        lines.append(f"Now: {_short(change.after)}")

    if change.note:
        lines.append(change.note)

    return ILLEGAL_CHARACTERS_RE.sub("", "\n".join(lines))


def _short(text: str, limit: int = 400) -> str:
    return text if len(text) <= limit else text[: limit - 3] + "..."


def _noteHeight(text: str) -> int:
    lines = sum(1 + len(line) // 42 for line in text.splitlines())
    return min(24 + 18 * lines, 400)


def _freeName(book, wanted: str, taken=()) -> str:
    """Sheet names can have 31 characters, and Budget and BUDGET are the same to Excel."""
    clean = re.sub(r"[\\/*?:\[\]]", " ", wanted).strip("'")[:31] or "Sheet"
    used = {name.casefold() for name in (*taken, *book.sheetnames)}
    name, number = clean, 2
    while name.casefold() in used:
        name = f"{clean[:26]} ({number})"
        number += 1

    return name


# The list


def _writeList(sheet, changes: list[Change], views: dict[str, _View], old_name: str, new_name: str, notes: list[str]) -> None:
    edits = [c for c in changes if not c.knock_on]
    recalculated = [c for c in changes if c.knock_on]
    sheet.sheet_properties.tabColor = _BAND
    sheet.sheet_view.showGridLines = False

    summary = f"{len(edits):,} change{'' if len(edits) == 1 else 's'}"
    if checks := sum(c.warning for c in edits):
        summary += f", {checks:,} worth checking"

    if recalculated:
        summary += f", {len(recalculated):,} recalculated result{'' if len(recalculated) == 1 else 's'}"

    put(sheet, 1, 1, summary).font = Font(name="Calibri", bold=True, size=16, color=_INK)
    lines = [f"From {old_name} to {new_name}"]
    if views:
        lines.append("The other sheets show the old version on the left and the new one on the right, with results "
                     f"instead of formulas. They are for reading: keep working in {new_name}.")

    for row, line in enumerate(lines + notes, 2):
        put(sheet, row, 1, line).font = Font(name="Calibri", size=11, color="55636B")

    row = len(lines + notes) + 3
    if views:
        for col, (look, text) in enumerate(_LEGEND.items(), 1):
            cell = put(sheet, row, col, text)
            cell.fill = PatternFill("solid", fgColor=FILLS[look])
            cell.font = Font(name="Calibri", size=11, color=_INK)
            cell.alignment = Alignment(horizontal="center")

        row += 2

    columns = [("Sheet", 18), ("Cell", 17), ("Where", 30), ("What changed", 32), ("Before", 30), ("After", 30), ("Note", 46)]
    for col, (title, width) in enumerate(columns, 1):
        cell = put(sheet, row, col, title)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=_BAND)
        cell.alignment = Alignment(vertical="center")
        sheet.column_dimensions[get_column_letter(col)].width = width

    header = row
    sheet.row_dimensions[header].height = 22

    line = Border(bottom=Side("thin", color="D9E0E3"))
    top = Alignment(vertical="top", wrap_text=True)
    font, bold = Font(name="Calibri", size=11, color=_INK), Font(name="Calibri", size=11, color=_INK, bold=True)
    link_font = Font(name="Calibri", size=11, color="0B5CAD", underline="single")
    fills = {look: PatternFill("solid", fgColor=color) for look, color in FILLS.items()}
    for number, change in enumerate(edits + recalculated):
        row += 1
        in_old = bool(change.spots and change.spots[0][0] == "old")
        address = f"{change.cell} (old file)" if in_old and change.cell else change.cell
        values = [change.sheet, address, change.where, change.label, change.before, change.after, change.note]
        for col, value in enumerate(values, 1):
            cell = put(sheet, row, col, value or None)
            cell.font, cell.alignment, cell.border = font, top, line

        kind = sheet.cell(row, 4)
        kind.fill, kind.font = fills[_lookOf(change)], bold if change.warning else font
        target = _target(change, views)
        if target and number < MAX_LINKS:
            cell = sheet.cell(row, 2 if address else 1)
            cell.hyperlink = Hyperlink(ref=cell.coordinate, location=target, tooltip=_tooltip(change))
            cell.font = link_font

    if edits:
        area = f"$A${header + 1}:${get_column_letter(len(columns))}${header + len(edits)}"
        name = DefinedName(LIST_NAME, attr_text=f"{quote_sheetname(sheet.title)}!{area}", hidden=True)
        sheet.parent.defined_names[LIST_NAME] = name

    if changes:
        sheet.auto_filter.ref = f"A{header}:{get_column_letter(len(columns))}{row}"

    sheet.freeze_panes = f"A{header + 1}"


def _lookOf(change: Change) -> str:
    if change.warning:
        return CHECK

    if change.knock_on:
        return RECALCULATED

    if change.kind.endswith(("_removed", "_cleared")):
        return REMOVED

    return ADDED if change.kind.endswith(("_added", "_filled")) and change.kind != "formula_added" else NEW_CELL


def _tooltip(change: Change) -> str:
    before, after = " ".join(change.before.split()), " ".join(change.after.split())
    detail = f"{_short(before, 80)}  ->  {_short(after, 80)}" if before and after else _short(before or after, 160)
    where = f" ({_short(change.where, 50)})" if change.where else ""

    return ILLEGAL_CHARACTERS_RE.sub("", f"{change.label}{where}{': ' if detail else ''}{detail}")[:250]


def _target(change: Change, views: dict[str, _View]) -> str | None:
    if change.in_macro or change.sheet not in views:
        return None

    view = views[change.sheet]
    title = view.title.replace("'", "''")
    if (place := view.place(change)) is None:
        return None if change.spots else f"'{title}'!A1"

    top, left, bottom, right = place
    first, last = f"{get_column_letter(left)}{top}", f"{get_column_letter(right)}{bottom}"

    return f"'{title}'!{first}" + (f":{last}" if last != first else "")
