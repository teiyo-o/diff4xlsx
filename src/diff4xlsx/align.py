"""Work out which row, column and sheet in the old file became which in the new one.

Comparing by position would report every row as changed as soon as someone inserts
a line at the top, so rows are matched by an ID or name, and columns by their header.
"""

from __future__ import annotations

from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from difflib import SequenceMatcher
from typing import Any, Iterable

from .model import Cell, Sheet

HEADER_SEARCH_ROWS = 30
MAX_KEY_CANDIDATES = 6  # of each sort
MAX_NOTE_PAIRS = 2_500
COMMON_VALUE_LIMIT = 200  # values in more rows than this say nothing about which row it is


class AxisMap:
    """Old-to-new positions along one axis (rows or columns) of a sheet."""

    def __init__(self, pairs: dict[int, int], old: Iterable[int], new: Iterable[int]):
        self.pairs = pairs
        self.reverse = {n: o for o, n in pairs.items()}
        self.removed = sorted(set(old) - pairs.keys())
        self.added = sorted(set(new) - self.reverse.keys())
        self.added_set = set(self.added)
        self._removed_set = set(self.removed)
        self._old_kept = sorted(pairs)
        self._new_kept = sorted(self.reverse)
        targets = [pairs[o] for o in self._old_kept]
        self.moved = len(targets) - _longest_increasing(targets)
        self.identity = (
            not self.removed and not self.added and all(o == n for o, n in pairs.items())
        )

    def map(self, position: int) -> int | None:
        """New position of an old one, or None if it was removed."""
        if position in self.pairs:
            return self.pairs[position]
        if position in self._removed_set:
            return None
        # An empty row or column: assume it moved together with the one before it.
        index = bisect_right(self._old_kept, position) - 1
        if index < 0:
            return position
        previous = self._old_kept[index]
        return self.pairs[previous] + position - previous

    def same_span(self, old_start: int, old_end: int, new_start: int, new_end: int) -> bool:
        """True if both ranges cover the same surviving rows or columns."""
        if self.identity:
            return (old_start, old_end) == (new_start, new_end)
        old = self._old_kept[bisect_left(self._old_kept, old_start):bisect_right(self._old_kept, old_end)]
        new = self._new_kept[bisect_left(self._new_kept, new_start):bisect_right(self._new_kept, new_end)]
        if len(old) != len(new):
            return False
        if not old:
            return (self.map(old_start), self.map(old_end)) == (new_start, new_end)
        if not self.moved:
            return self.pairs[old[0]] == new[0] and self.pairs[old[-1]] == new[-1]
        return {self.pairs[o] for o in old} == set(new)


@dataclass
class SheetMatch:
    old: Sheet
    new: Sheet
    old_header: int | None
    new_header: int | None
    rows: AxisMap
    cols: AxisMap
    key: tuple[int, int] | None = None  # (old column, new column) that identifies a row
    renamed_cols: list[tuple[int, int]] = field(default_factory=list)
    table_side: str = ""  # "old" or "new" if only that one is a CSV or web page


# ---------------------------------------------------------------- sheets


def match_sheets(old: dict[str, Sheet], new: dict[str, Sheet]) -> dict[str, str]:
    """Map old sheet names to new ones. A sheet missing from the map was removed."""
    pairs = {name: name for name in old if name in new}
    left_new = [name for name in new if name not in pairs]
    for name in [name for name in old if name not in pairs]:
        contents = _sheet_contents(old[name])
        scored = [(_overlap(contents, _sheet_contents(new[other])), other) for other in left_new]
        if scored:
            score, best = max(scored, key=lambda item: item[0])
            if score >= 0.6:
                pairs[name] = best
                left_new.remove(best)
    return pairs


def closest_sheet(table: Sheet, sheets: dict[str, Sheet]) -> str:
    """Name of the sheet that has the most in common with a table."""
    contents = _sheet_contents(table)
    return max(sheets, key=lambda name: _overlap(contents, _sheet_contents(sheets[name])))


def _sheet_contents(sheet: Sheet) -> Counter:
    return Counter(_norm(c) for cells in sheet.rows.values() for c in cells.values())


# ---------------------------------------------------------------- one sheet


def match_sheet(old: Sheet, new: Sheet, key: str | None = None) -> SheetMatch:
    old_header, new_header = find_header(old), find_header(new)
    cols, renamed = _match_columns(old, new, old_header, new_header)

    pairs: dict[int, int] = {}
    if old_header is not None and new_header is not None:
        pairs[old_header] = new_header
    old_top = [r for r in old.rows if old_header is not None and r < old_header]
    new_top = [r for r in new.rows if new_header is not None and r < new_header]
    old_data = [r for r in old.rows if old_header is None or r > old_header]
    new_data = [r for r in new.rows if new_header is None or r > new_header]

    # Titles and notes above the table.
    top = _match_leftovers(old, new, old_top, new_top, cols, None)
    pairs.update(top)
    rest_old = [r for r in old_top if r not in top]
    rest_new = [r for r in new_top if r not in top.values()]
    if len(rest_old) == len(rest_new):
        pairs.update(zip(rest_old, rest_new))

    key_cols = _pick_key(old, new, old_data, new_data, cols, old_header, new_header, key)
    data: dict[int, int] = {}
    if key_cols:
        data = _match_by_key(old, new, old_data, new_data, key_cols, cols)
    matched_new = set(data.values())
    data.update(
        _match_leftovers(
            old,
            new,
            [r for r in old_data if r not in data],
            [r for r in new_data if r not in matched_new],
            cols,
            key_cols,
        )
    )
    pairs.update(data)
    rows = AxisMap(pairs, old.rows, new.rows)
    return SheetMatch(old, new, old_header, new_header, rows, cols, key_cols, renamed)


def find_header(sheet: Sheet) -> int | None:
    """The first row that is about as full of text as any other near the top."""
    top = sorted(sheet.rows)[:HEADER_SEARCH_ROWS]
    if not top:
        return None
    counts = {
        r: sum(isinstance(c.value, str) and not c.formula for c in sheet.rows[r].values())
        for r in top
    }
    if max(counts.values()) < 2:  # headers may be numbers, such as years
        counts = {r: len(sheet.rows[r]) for r in top}
    if max(counts.values()) < 2:
        return None
    return next(r for r in top if counts[r] >= 0.8 * max(counts.values()))


def header_text(sheet: Sheet, header: int | None, col: int) -> str:
    cell = sheet.get(header, col) if header is not None else None
    return "" if cell is None or cell.value is None else " ".join(str(cell.value).split())


# ---------------------------------------------------------------- columns


def _match_columns(old: Sheet, new: Sheet, old_header, new_header):
    old_cols, new_cols = old.columns, new.columns
    old_names = _numbered_names(old, old_header, old_cols)
    new_names = _numbered_names(new, new_header, new_cols)
    by_name = {name: col for col, name in new_names.items()}
    pairs = {col: by_name[name] for col, name in old_names.items() if name in by_name}

    if len(pairs) * 2 < min(len(old_names), len(new_names)):
        # The "headers" have little in common, so there probably aren't any.
        same = {col: col for col in old_cols if col in set(new_cols)}
        return AxisMap(same, old_cols, new_cols), []

    renamed = []
    taken = set(pairs.values())
    for col in [c for c in old_cols if c not in pairs]:
        contents = _column_contents(old, old_header, col)
        best, best_score = None, 0.0
        for other in [c for c in new_cols if c not in taken]:
            if not _same_gap(col, other, pairs):
                continue
            score = _overlap(contents, _column_contents(new, new_header, other))
            if col not in old_names and other not in new_names and col == other:
                score = max(score, 0.6)  # neither has a header: go by position
            if score > best_score:
                best, best_score = other, score
        if best is not None and best_score >= 0.6 and (len(contents) >= 3 or best_score == 1):
            pairs[col] = best
            taken.add(best)
            if col in old_names or best in new_names:
                renamed.append((col, best))
        elif best is not None and best == col and col not in old_names and best not in new_names:
            pairs[col] = best
            taken.add(best)
    return AxisMap(pairs, old_cols, new_cols), renamed


def _numbered_names(sheet: Sheet, header, cols) -> dict[int, tuple[str, int]]:
    """Header of each column, numbered so that repeated headers stay distinct."""
    seen: Counter = Counter()
    names = {}
    for col in cols:
        text = header_text(sheet, header, col).casefold()
        if text:
            seen[text] += 1
            names[col] = (text, seen[text])
    return names


def _same_gap(old_col: int, new_col: int, pairs: dict[int, int]) -> bool:
    """True if both columns sit between the same matched neighbours."""
    before = max((o for o in pairs if o < old_col), default=None)
    after = min((o for o in pairs if o > old_col), default=None)
    return (before is None or pairs[before] < new_col) and (
        after is None or new_col < pairs[after]
    )


def _column_contents(sheet: Sheet, header, col) -> Counter:
    return Counter(
        _norm(cells[col])
        for row, cells in sheet.rows.items()
        if col in cells and (header is None or row > header)
    )


# ---------------------------------------------------------------- rows


def _pick_key(old, new, old_rows, new_rows, cols, old_header, new_header, wanted):
    """Choose the column pair that identifies rows, such as an ID or a name."""
    if wanted:
        for o, n in cols.pairs.items():
            names = {
                header_text(old, old_header, o).casefold(),
                header_text(new, new_header, n).casefold(),
            }
            if " ".join(wanted.split()).casefold() in names:
                return o, n

    # Names and the first column are the likely IDs. Other numbers can be unique by chance.
    likely, unlikely = [], []
    line_numbers = None
    first = min(cols.pairs, default=None)
    for o, n in sorted(cols.pairs.items()):
        old_keys = _key_values(old, old_rows, o)
        new_keys = _key_values(new, new_rows, n)
        if not old_keys or not new_keys:
            continue
        shared = old_keys.keys() & new_keys.keys()
        if len(shared) * 2 < min(len(old_keys), len(new_keys)):
            continue
        if o == first and _is_line_number(old_keys):
            line_numbers = (o, n)
        is_text = sum(kind == "text" for kind, _ in old_keys) * 2 > len(old_keys)
        is_likely = is_text or (o == first and not _is_line_number(old_keys))
        group = likely if is_likely else unlikely
        if len(group) == MAX_KEY_CANDIDATES:
            continue
        # A good key pairs up rows whose other cells agree as well.
        agreement = 0.0
        for k in shared:
            old_row, new_row = old_keys[k][0], new_keys[k][0]
            typed = sum(not cell.formula for cell in old.rows[old_row].values())
            equal = _equal_cells(old, new, old_row, new_row, cols)
            agreement += (equal - 1) / (typed - 1) if typed > 1 else 1
        group.append(((o, n), agreement / len(shared)))

    if likely:
        best = max(share for _, share in likely)
        chosen = next(pair for pair, share in likely if share >= 0.8 * best)
        # 1, 2, 3 in the first column can be IDs or just line numbers, which all shift
        # when a row is inserted. Take what explains the new file with fewer changes.
        if line_numbers and line_numbers != chosen:
            costs = [
                _count_differences(old, new, old_rows, new_rows, pair, cols)
                for pair in (line_numbers, chosen)
            ]
            return line_numbers if costs[0] <= costs[1] else chosen
        return chosen
    pair, share = max(unlikely, key=lambda item: item[1], default=(None, 0))
    return pair if share >= 0.5 else None


def _count_differences(old, new, old_rows, new_rows, pair, cols) -> int:
    """Cells that would be reported if this column pair identified the rows."""
    matched = _match_by_key(old, new, old_rows, new_rows, pair, cols)
    count = sum(len(old.rows[r]) for r in old_rows if r not in matched)
    count += sum(len(new.rows[r]) for r in set(new_rows) - set(matched.values()))
    return count + sum(
        max(len(old.rows[o]), len(new.rows[n])) - _equal_cells(old, new, o, n, cols)
        for o, n in matched.items()
    )


def _is_line_number(keys: dict) -> bool:
    """True for 1, 2, 3 and so on, which say where a row is and not what it is."""
    numbers = {text for kind, text in keys if kind == "number"}
    return sum(str(i) in numbers for i in range(1, len(keys) + 1)) >= 0.9 * len(keys)


def _key_values(sheet: Sheet, rows, col) -> dict[Any, list[int]] | None:
    """Rows by value in this column, or None if the column can't identify rows."""
    found = defaultdict(list)
    count = 0
    for row in rows:
        cell = sheet.get(row, col)
        if cell is None or cell.formula or isinstance(cell.value, (bool, date, datetime)):
            continue
        if isinstance(cell.value, float) and not cell.value.is_integer():
            continue
        found[_norm(cell)].append(row)
        count += 1
    if count < 0.7 * len(rows) or len(found) < 0.9 * count:
        return None
    return found


def _match_by_key(old, new, old_rows, new_rows, key_cols, cols) -> dict[int, int]:
    old_groups, new_groups = defaultdict(list), defaultdict(list)
    for sheet, rows, col, groups in (
        (old, old_rows, key_cols[0], old_groups),
        (new, new_rows, key_cols[1], new_groups),
    ):
        for row in rows:
            cell = sheet.get(row, col)
            if cell is not None:
                groups[_norm(cell)].append(row)

    pairs = {}
    for value, old_group in old_groups.items():
        new_group = list(new_groups.get(value, ()))
        for row in old_group:
            if not new_group:
                break
            if len(new_group) == 1:
                best = new_group[0]
            else:
                best = max(new_group, key=lambda r: _equal_cells(old, new, row, r, cols))
            pairs[row] = best
            new_group.remove(best)
    return pairs


def _match_leftovers(old, new, old_rows, new_rows, cols, key_cols) -> dict[int, int]:
    """Match rows without a usable key by how many cells they have in common."""
    if not old_rows or not new_rows:
        return {}
    pairs: dict[int, int] = {}
    key_old = key_cols[0] if key_cols else None

    def constants(sheet, row, mapping):
        return {
            mapping[c]: _norm(cell)
            for c, cell in sheet.rows[row].items()
            if c in mapping and not cell.formula
        }

    same = {o: o for o in cols.pairs}
    old_values = {r: constants(old, r, same) for r in old_rows}
    new_values = {r: constants(new, r, cols.reverse) for r in new_rows}

    # Identical rows first, in order.
    identical = defaultdict(list)
    for row in new_rows:
        if new_values[row]:
            identical[tuple(sorted(new_values[row].items()))].append(row)
    for row in old_rows:
        matches = identical.get(tuple(sorted(old_values[row].items())))
        if matches:
            pairs[row] = matches.pop(0)

    # Then the closest ones. The index avoids comparing every row with every other.
    taken = set(pairs.values())
    index = defaultdict(list)
    for row in new_rows:
        if row not in taken:
            for item in new_values[row].items():
                index[item].append(row)
    scored = []
    for row in old_rows:
        if row in pairs:
            continue
        candidates = {
            other
            for item in old_values[row].items()
            if len(index.get(item, ())) <= COMMON_VALUE_LIMIT
            for other in index.get(item, ())
        }
        for other in candidates:
            a = {c: v for c, v in old_values[row].items() if c != key_old}
            b = {c: v for c, v in new_values[other].items() if c != key_old}
            equal = sum(b.get(c) == v for c, v in a.items())
            total = max(len(a), len(b))
            if not equal:
                continue
            # A different ID or name normally means a different row, so matching
            # these as "renamed" takes much stronger evidence.
            has_keys = key_old in old_values[row] and key_old in new_values[other]
            needed, least = (0.75, 2) if has_keys else (0.5, 1)
            if equal >= least and equal / total >= needed:
                scored.append((-equal / total, abs(row - other), row, other))
    for _, _, row, other in sorted(scored):
        if row not in pairs and other not in taken:
            pairs[row] = other
            taken.add(other)

    # Notes: a row with a single text can only be recognized by similar wording.
    old_notes = [r for r in old_rows if r not in pairs and _is_note(old_values[r])]
    new_notes = [r for r in new_rows if r not in taken and _is_note(new_values[r])]
    if len(old_notes) * len(new_notes) <= MAX_NOTE_PAIRS:
        for row in old_notes:
            for other in new_notes:
                (col, (_, a)), (new_col, (_, b)) = *old_values[row].items(), *new_values[other].items()
                if (
                    other not in taken
                    and col == new_col
                    and abs(row - other) <= 1 + abs(len(old.rows) - len(new.rows))
                    and SequenceMatcher(None, a, b).ratio() >= 0.7
                ):
                    pairs[row] = other
                    taken.add(other)
                    break

    # Rows that hold nothing but formulas: only their order tells which is which.
    old_formulas = [r for r in old_rows if r not in pairs and not old_values[r]]
    new_formulas = [r for r in new_rows if r not in taken and not new_values[r]]
    pairs.update(zip(old_formulas, new_formulas))
    return pairs


def _is_note(values: dict[int, tuple[str, str]]) -> bool:
    """True for a row whose only cell is a text of several words."""
    return len(values) == 1 and all(k == "text" and " " in text for k, text in values.values())


# ---------------------------------------------------------------- helpers


def _equal_cells(old, new, old_row, new_row, cols) -> int:
    new_cells = new.rows[new_row]
    return sum(
        c in cols.pairs
        and cols.pairs[c] in new_cells
        and not cell.formula
        and _norm(cell) == _norm(new_cells[cols.pairs[c]])
        for c, cell in old.rows[old_row].items()
    )


def _norm(cell: Cell) -> tuple[str, str]:
    """A sortable, hashable form of a cell for matching (not for reporting)."""
    value = cell.formula or cell.value
    if isinstance(value, bool):
        return "bool", str(value)
    if isinstance(value, (int, float)):
        return "number", f"{value:.15g}"
    if isinstance(value, str):
        return "text", " ".join(value.split()).casefold()
    return type(value).__name__, str(value)


def _overlap(a: Counter, b: Counter) -> float:
    largest = max(a.total(), b.total())
    return (a & b).total() / largest if largest else 0.0


def _longest_increasing(values: list[int]) -> int:
    tails: list[int] = []
    for value in values:
        spot = bisect_left(tails, value)
        tails[spot:spot + 1] = [value]
    return len(tails)
