"""Edge cases, on small tables written directly in the tests."""

import random

import pytest

from diff4xlsx import compare_workbooks
from diff4xlsx.loader import Cell, Sheet


def make(rows, name="Sheet1"):
    """A sheet from a list of rows. Text starting with "=" is a formula without a result,
    and a tuple is a formula with one."""
    sheet = Sheet(name)
    for r, row in enumerate(rows, 1):
        for c, value in enumerate(row, 1):
            if value is None:
                continue
            if isinstance(value, tuple):
                cell = Cell(value[1], value[0])
            elif isinstance(value, str) and value.startswith("="):
                cell = Cell(None, value)
            else:
                cell = Cell(value)
            sheet.rows.setdefault(r, {})[c] = cell
    return sheet


def diff(old, new, key=None):
    changes = compare_workbooks({"Sheet1": make(old)}, {"Sheet1": make(new)}, key)
    return [(c.kind, c.cell) for c in changes]


STOCK = [
    ["Item", "Price", "Count", "Value"],
    ["Pen", 2, 10, "=B2*C2"],
    ["Pad", 3, 20, "=B3*C3"],
    ["Ink", 9, 30, "=B4*C4"],
    ["Total", None, None, "=SUM(D2:D4)"],
]


def test_inserted_row_does_not_report_shifted_formulas():
    new = [
        STOCK[0],
        ["Clip", 1, 5, "=B2*C2"],
        ["Pen", 2, 10, "=B3*C3"],
        ["Pad", 3, 20, "=B4*C4"],
        ["Ink", 9, 30, "=B5*C5"],
        ["Total", None, None, "=SUM(D2:D5)"],
    ]
    assert diff(STOCK, new) == [("row_added", "Row 2")]


def test_inserted_column_does_not_report_shifted_formulas():
    new = [
        ["Item", "Colour", "Price", "Count", "Value"],
        ["Pen", "red", 2, 10, "=C2*D2"],
        ["Pad", "blue", 3, 20, "=C3*D3"],
        ["Ink", "black", 9, 30, "=C4*D4"],
        ["Total", None, None, None, "=SUM(E2:E4)"],
    ]
    assert diff(STOCK, new) == [("column_added", "B")]


def test_deleted_last_row_shrinks_the_total_silently():
    new = STOCK[:3] + [["Total", None, None, "=SUM(D2:D3)"]]
    assert diff(STOCK, new) == [("row_removed", "Row 4")]


def test_formula_pointing_at_another_cell_is_reported():
    new = [row[:] for row in STOCK]
    new[2][3] = "=B3*C4"
    assert diff(STOCK, new) == [("formula_changed", "D3")]


def test_total_that_lost_a_row_is_reported():
    new = [row[:] for row in STOCK]
    new[4][3] = "=SUM(D2:D3)"
    assert diff(STOCK, new) == [("formula_changed", "D5")]


def test_dollar_signs_spaces_and_case_in_formulas_are_ignored():
    new = [row[:] for row in STOCK]
    new[4][3] = "=sum( $D$2:$D$4 )"
    assert diff(STOCK, new) == []


def test_formulas_over_several_sheets():
    def book(formula):
        data = [["Item", "Price"], ["a", 1], ["b", 2]]
        sheets = {name: make(data, name) for name in ("Jan", "Feb", "Mar")}
        return {**sheets, "Sum": make([["What", "Value"], ["All", formula]], "Sum")}

    old = book("=SUM(Jan:Mar!B2)")
    assert compare_workbooks(old, book("=SUM(Jan:Mar!B2)")) == []
    assert [c.kind for c in compare_workbooks(old, book("=SUM(Jan:Feb!B2)"))] == ["formula_changed"]


def test_rows_with_only_formulas():
    old = [["Item", "Price"], ["a", 1], ["b", 2], [None, "=SUM(B2:B3)"], [None, "=B4/2"]]
    new = [*old[:4], [None, "=B4/3"]]
    assert diff(old, old) == []
    assert diff(old, new) == [("formula_changed", "B5")]


def test_swapped_columns_are_mentioned():
    old = [["Item", "Price", "Count"], ["a", 1, 7], ["b", 2, 8]]
    new = [["Item", "Count", "Price"], ["a", 7, 1], ["b", 8, 3]]
    assert diff(old, new) == [("columns_reordered", ""), ("value_changed", "C3")]


def test_running_total_does_not_warn_about_new_rows():
    old = [["Day", "Sold", "So far"]] + [[f"d{i}", i, f"=SUM(B$2:B{i + 1})"] for i in range(1, 6)]
    new = [["Day", "Sold", "So far"]] + [[f"d{i}", i, f"=SUM(B$2:B{i + 1})"] for i in range(1, 7)]
    assert diff(old, new) == [("row_added", "Row 7")]


def test_new_column_left_out_of_row_totals_is_one_warning():
    old = [["Team", "Q1", "Q2", "Total"]] + [[t, 5, 6, f"=SUM(B{r}:C{r})"] for r, t in enumerate("abc", 2)]
    new = [["Team", "Q1", "Q2", "Q3", "Total"]] + [
        [t, 5, 6, 7, f"=SUM(B{r}:C{r})"] for r, t in enumerate("abc", 2)
    ]
    assert diff(old, new) == [("column_added", "D"), ("missing_from_total", "Column D")]


@pytest.mark.parametrize(
    "before, after, kind",
    [
        (1200, "1200", "number_as_text"),
        ("1200", 1200, "text_as_number"),
        (("=1/1", 1), ("=1/0", "#DIV/0!"), "new_error"),
        ("=1+1", 2, "formula_replaced"),
        (2, "=1+1", "formula_added"),
        ("yes", "Yes", "value_changed"),
        ("a b", "a  b", "value_changed"),
        (True, 1, "value_changed"),
        (5, None, "cell_cleared"),
        (None, 5, "cell_filled"),
        (("=NOW()", 1), ("=NOW()", 2), "result_changed"),
        (0.1 + 0.2, 0.3, None),
        (5, 5.0, None),
    ],
)
def test_kinds_of_cell_changes(before, after, kind):
    old = [["Item", "Note", "X"], ["a", "one", before], ["b", "two", 8], ["c", "three", 9]]
    new = [["Item", "Note", "X"], ["a", "one", after], ["b", "two", 8], ["c", "three", 9]]
    assert diff(old, new) == ([(kind, "C2")] if kind else [])


def test_rows_without_an_id_and_with_duplicates():
    old = [["Name", "City", "Paid"], ["Ann", "Rome", "yes"], ["Ann", "Rome", "yes"], ["Bob", "Oslo", "no"]]
    new = [["Name", "City", "Paid"], ["Ann", "Rome", "yes"], ["Bob", "Oslo", "yes"]]
    assert sorted(diff(old, new)) == [("row_removed", "Row 3"), ("value_changed", "C3")]


def test_line_numbers_are_not_used_as_ids():
    names = ["pen", "pad", "ink", "cap", "jar", "mug"]
    old = [["No", "Item", "Price"]] + [[i, n, len(n) * 7 + i] for i, n in enumerate(names, 1)]
    new = [old[0], [1, "bag", 99]] + [[no + 1, item, price] for no, item, price in old[1:]]
    found = diff(old, new)
    assert ("row_added", "Row 2") in found
    assert not [f for f in found if f[1].startswith(("B", "C"))]  # only the numbers shifted


def test_renamed_row_with_the_same_numbers_is_one_change():
    old = [["Item", "Jan", "Feb", "Mar"], ["Rent", 10, 20, 30], ["Travel", 41, 52, 63], ["Food", 7, 8, 9]]
    new = [["Item", "Jan", "Feb", "Mar"], ["Rent", 10, 20, 30], ["Trips", 41, 52, 63], ["Food", 7, 8, 9]]
    assert diff(old, new) == [("value_changed", "A3")]


def test_replaced_person_is_not_a_renamed_row():
    old = [["ID", "Name", "Team", "Role", "Pay"], [1, "Ann", "IT", "Dev", 10], [2, "Bob", "HR", "Lead", 20], [3, "Cid", "IT", "Ops", 30]]
    new = [["ID", "Name", "Team", "Role", "Pay"], [1, "Ann", "IT", "Dev", 10], [4, "Dee", "HR", "Lead", 25], [3, "Cid", "IT", "Ops", 30]]
    assert sorted(diff(old, new)) == [("row_added", "Row 3"), ("row_removed", "Row 3")]


def test_key_can_be_chosen():
    old = [["Name", "Code", "Qty"], ["x", "A", 1], ["y", "B", 2], ["z", "C", 3]]
    new = [["Name", "Code", "Qty"], ["x", "B", 2], ["y", "A", 1], ["z", "C", 3]]
    assert diff(old, new, key="code") == [
        ("rows_reordered", ""), ("value_changed", "A2"), ("value_changed", "A3"),
    ]


def test_table_without_headers():
    old = [[1, 2, 3], [4, 5, 6], [7, 8, 9]]
    new = [[1, 2, 3], [4, 5, 60], [7, 8, 9]]
    assert diff(old, new) == [("value_changed", "C2")]


def test_note_typed_beside_the_table():
    old = [["Item", "Price"], ["a", 1], ["b", 2]]
    new = [["Item", "Price"], ["a", 1, None, "check this"], ["b", 2]]
    assert diff(old, new) == [("cell_filled", "D2")]


def test_edited_note_is_one_change():
    table = [["Item", "Price"], ["a", 1], ["b", 2]]
    old = [*table, ["Prices are valid until the end of March"], ["Ask Ann about discounts"]]
    new = [*table, ["Prices are valid until the end of April"], ["All sales are final"]]
    assert sorted(diff(old, new)) == [
        ("row_added", "Row 5"), ("row_removed", "Row 5"), ("value_changed", "A4"),
    ]


def test_empty_sheets():
    assert diff([], []) == []
    assert diff([], [["a", "b"]]) == [("row_added", "Row 1")]


def test_renamed_sheet_and_formulas_that_point_at_it():
    data = [["Item", "Price"], ["a", 1], ["b", 2]]
    link = [["What", "Value"], ["Sum", "=SUM('My data'!B2:B3)"]]
    link_new = [["What", "Value"], ["Sum", "=SUM(Data!B2:B3)"]]
    old = {"My data": make(data, "My data"), "Main": make(link, "Main")}
    new = {"Data": make(data, "Data"), "Main": make(link_new, "Main")}
    assert [c.kind for c in compare_workbooks(old, new)] == ["sheet_renamed"]


@pytest.mark.parametrize("block", range(6))
def test_random_edits_are_found_exactly(block):
    for seed in range(block * 50, block * 50 + 50):
        _check_random_edits(random.Random(seed), seed)


def _check_random_edits(rng, seed):
    """Build a random table, edit a copy at random and compare the result with the edits."""
    count = rng.randint(8, 60)
    ids = rng.sample(range(1000, 9999), count + 6)
    records = [
        [f"P-{i}", rng.choice(["red", "blue", "green"]), rng.randint(1, 500), rng.randint(501, 999)]
        for i in ids
    ]
    old_records, spare = [r[:] for r in records[:count]], [r[:] for r in records[count:]]
    new_records = [r[:] for r in old_records]
    expected = []

    edited = rng.sample(range(count), rng.randint(0, 4))
    changed = {}
    for index in edited:
        col = rng.randint(1, 3)
        new_records[index][col] = "pink" if col == 1 else new_records[index][col] + 1000
        changed[new_records[index][0]] = col
    for index in sorted(rng.sample([i for i in range(count) if i not in edited], rng.randint(0, 3)), reverse=True):
        expected.append(("row_removed", f"Row {index + 2}"))
        del new_records[index]
    if rng.random() < 0.3:
        rng.shuffle(new_records)
    added = spare[: rng.randint(0, 3)]
    for record in added:
        new_records.insert(rng.randint(0, len(new_records)), record)

    order = {r[0]: i for i, r in enumerate(old_records)}
    kept = [order[r[0]] for r in new_records if r[0] in order]
    if kept != sorted(kept):
        expected.append(("rows_reordered", ""))
    for row, record in enumerate(new_records, 2):
        if record in added:
            expected.append(("row_added", f"Row {row}"))
        elif record[0] in changed:
            expected.append(("value_changed", f"{'ABCD'[changed[record[0]]]}{row}"))

    def table(rows):
        body = [[*r, f"=C{n}*D{n}"] for n, r in enumerate(rows, 2)]
        total = ["Total", None, None, None, f"=SUM(E2:E{len(rows) + 1})"]
        return [["Code", "Colour", "Count", "Price", "Value"], *body, total]

    assert sorted(diff(table(old_records), table(new_records))) == sorted(expected), f"seed {seed}"
