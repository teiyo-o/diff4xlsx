"""The workbook with both versions side by side."""

import random
from datetime import datetime
from pathlib import Path

import openpyxl
import pytest
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string

from diff4xlsx import sidebyside
from diff4xlsx.cli import main
from diff4xlsx.files import compareFiles
from diff4xlsx.sidebyside import (
    ADDED, CHECK, CORNER_NAME, FILLS, LIST_NAME, NEW_CELL, NEW_ROW, NOTHING, OLD_CELL, OLD_ROW, RECALCULATED, REMOVED,
    TOP,
)

SAMPLES = Path(__file__).parent.parent / "samples"
LOOKS = {color: look for look, color in FILLS.items()}


def save(path, *sheets):
    book = openpyxl.Workbook()
    book.remove(book.active)
    for name, rows in sheets:
        sheet = book.create_sheet(name)
        for row in rows:
            sheet.append(row)

    book.save(path)

    return path


def compared(tmp_path, old, new, key=None):
    path = tmp_path / "compared.xlsx"
    compareFiles(old, new, key).save(path)
    return openpyxl.load_workbook(path)


def look(cell):
    if cell.fill.fill_type == "lightUp":
        return NOTHING

    return LOOKS.get(cell.fill.fgColor.rgb[-6:], "") if cell.fill.fill_type else ""


def halves(sheet):
    """Both versions, read back with the row numbers and column letters that the sheet shows."""
    middle = sheet[sheet.defined_names[CORNER_NAME].attr_text.split("!")[1].replace("$", "")].column
    for first in (1, middle):
        half = {}
        for row in range(TOP + 1, sheet.max_row + 1):
            for col in range(first + 1, first + middle - 1):
                number, letter = sheet.cell(row, first).value, sheet.cell(2, col).value
                cell = sheet.cell(row, col)
                if number and letter:
                    half[f"{letter}{number}"] = cell
                else:
                    assert cell.value is None, f"{cell.coordinate} says nothing about where it is from"

        yield half


def looks(half):
    return {spot: look(cell) for spot, cell in half.items() if look(cell)}


def values(cells):
    return {spot: round(c.value, 9) if isinstance(c.value, float) else c.value for spot, c in cells.items() if c.value is not None}


def inFile(path, sheet=0):
    sheet = openpyxl.load_workbook(path, data_only=True).worksheets[sheet]
    return values({c.coordinate: c for row in sheet.iter_rows() for c in row})


def checkLines(sheet):
    """What looks unchanged must be the same on both sides, and every colored edit must not be."""
    middle = sheet[sheet.defined_names[CORNER_NAME].attr_text.split("!")[1].replace("$", "")].column
    for row in range(TOP + 1, sheet.max_row + 1):
        for col in range(2, middle):
            a, b = sheet.cell(row, col), sheet.cell(row, col + middle - 1)
            if look(a) in ("", OLD_ROW) and look(b) in ("", NEW_ROW):
                assert a.value == b.value, (a.coordinate, b.coordinate)

            if look(b) == NEW_CELL and look(a) == OLD_CELL:
                assert a.value != b.value, (a.coordinate, b.coordinate)

            if look(a) == look(b) == NOTHING:  # an added row crosses a removed column
                continue

            assert (look(a) == NOTHING) == (look(b) == ADDED) or look(b) == CHECK, a.coordinate
            assert (look(b) == NOTHING) == (look(a) == REMOVED) or look(a) == OLD_CELL, b.coordinate


def testBudgetSample(tmp_path):
    book = compared(tmp_path, SAMPLES / "budget_old.xlsx", SAMPLES / "budget_new.xlsx")
    sheet = book["Budget"]
    assert book.active is sheet and book.sheetnames == ["Changes", "Budget", "Summary"]
    assert (sheet["B1"].value, sheet["K1"].value) == ("Old:  budget_old.xlsx", "New:  budget_new.xlsx")
    old, new = map(looks, halves(sheet))
    assert (old["D5"], new["D5"], old["A5"], new["A5"]) == (OLD_CELL, NEW_CELL, OLD_ROW, NEW_ROW)
    assert {new[f"{c}7"] for c in "ABCDEFGH"} == {ADDED} and {old[f"{c}8"] for c in "ABCDEFGH"} == {REMOVED}
    assert (old["D13"], new["D13"], old["E13"], new["E13"]) == (OLD_CELL, CHECK, RECALCULATED, RECALCULATED)
    assert "A4" not in old and "A4" not in new
    # The added row 7 has a hatched line on the left, the removed one has it on the right.
    assert [sheet.cell(9, c).value for c in (1, 10)] == [None, 7] and look(sheet["B9"]) == NOTHING
    assert [sheet.cell(11, c).value for c in (1, 10)] == [8, None] and look(sheet["K11"]) == NOTHING
    cell = dict(zip("on", halves(sheet)))["n"]["D13"]
    assert cell.value == 21300 and "Was: =SUM(D4:D12)" in cell.comment.text  # results, not formulas
    assert sheet["N7"].comment is None and sheet["N7"].number_format == "#,##0"  # both values can be seen
    assert sheet.freeze_panes == "A6" and not sheet.sheet_view.showRowColHeaders


@pytest.mark.parametrize("name", ["budget", "employees", "price_list"])
def testBothFilesAreComplete(tmp_path, name):
    files = SAMPLES / f"{name}_old.xlsx", SAMPLES / f"{name}_new.xlsx"
    book = compared(tmp_path, *files)
    for sheet in book.worksheets[1:]:
        checkLines(sheet)
        for path, half in zip(files, halves(sheet)):
            names = openpyxl.load_workbook(path).sheetnames
            if sheet.title in names:
                assert values(half) == inFile(path, names.index(sheet.title))
            else:
                assert not values(half)


def testRandomTables(tmp_path):
    rng = random.Random(7)
    for turn in range(60):
        names = [f"Item {i}" for i in rng.sample(range(900), 14)]
        heads = ["Name", "Price", "Stock", "Place", "Group"]
        table = [[n, rng.randint(1, 999), rng.randint(1, 99), rng.choice("ABCDE") + "1", f"g{i}"] for i, n in enumerate(names)]
        new = [list(r) for r in table]
        for _ in range(rng.randint(0, 4)):
            new.pop(rng.randrange(len(new)))

        for i in range(rng.randint(0, 3)):
            new.insert(rng.randint(0, len(new)), [f"New {i}", 5, 6, "Z9", f"n{i}"])

        for _ in range(rng.randint(1, 3)):
            rng.choice(new)[1] = rng.randint(1000, 2000)

        if rng.random() < 0.3:
            rng.choice(new)[3] = None

        if rng.random() < 0.2:
            rng.shuffle(new)

        new_heads = heads
        if rng.random() < 0.4:
            gone = rng.randint(1, 4)
            new_heads, new = [h for i, h in enumerate(heads) if i != gone], [r[:gone] + r[gone + 1:] for r in new]

        gaps = [[[]] * rng.randint(0, 2) for _ in range(2)]  # empty rows above the table
        a = save(tmp_path / "a.xlsx", ("S", [["Stock list"], *gaps[0], heads, *table]))
        b = save(tmp_path / "b.xlsx", ("S", [["Stock list"], *gaps[1], new_heads, *new]))
        if turn % 2:
            a, b = b, a

        sheet = compared(tmp_path, a, b)["S"]
        assert [values(half) for half in halves(sheet)] == [inFile(a), inFile(b)]
        checkLines(sheet)


def testRemovedColumnAndClearedCell(tmp_path):
    a = save(tmp_path / "a.xlsx", ("S", [["Id", "Old", "Name", "Sum"], ["x1", 7, "Ann", 1], ["x2", 8, "Bob", 2], ["x3", 9, "Cid", 3]]))
    b = save(tmp_path / "b.xlsx", ("S", [["Id", "Name", "Sum"], ["x1", "Ann", 1], ["x2", "Bob", None], ["x3", "Cid", 4]]))
    sheet = compared(tmp_path, a, b)["S"]
    assert [c.value for c in sheet[2]] == [None, *"ABCD", None, "A", None, "B", "C"]
    assert {look(sheet.cell(r, 3)) for r in range(3, 7)} == {REMOVED}
    assert {look(sheet.cell(r, 8)) for r in range(3, 7)} == {NOTHING}
    old, new = map(looks, halves(sheet))
    assert (old["D3"], new["C3"], old["D4"], new["C4"]) == (OLD_CELL, NEW_ROW, OLD_CELL, NEW_CELL)


def testSheetsAddedRemovedRenamedAndUnchanged(tmp_path):
    same, renamed = [["Id", "Name"], [1, "a"], [2, "b"]], [["Key", "Word"], ["k", "l"], ["m", "n"]]
    a = save(tmp_path / "a.xlsx", ("Data", same), ("Jan", renamed), ("Gone", [["Old", "Things"], ["q", "w"]]))
    b = save(tmp_path / "b.xlsx", ("Data", same), ("Feb", renamed), ("Changes", [["Totally", "New"], ["e", "r"]]))
    book = compared(tmp_path, a, b)
    assert book.sheetnames == ["Changes (2)", "Feb", "Changes", "Gone"]
    assert any("left out here: Data." in str(c.value) for c in book["Changes (2)"]["A"])
    assert book["Feb"]["B1"].value == "Old:  a.xlsx  (Jan)"
    old, new = map(looks, halves(book["Changes"]))
    assert not old and set(new.values()) == {ADDED} and "doesn't have this sheet" in book["Changes"]["B1"].value
    old, new = map(looks, halves(book["Gone"]))
    assert not new and set(old.values()) == {REMOVED}


def testListLinksToEachChange(tmp_path):
    book = compared(tmp_path, SAMPLES / "budget_old.xlsx", SAMPLES / "budget_new.xlsx")
    sheet = book["Changes"]
    area = book.defined_names[LIST_NAME].attr_text.split("!")[1].replace("$", "")
    rows = {row[1].value: (row[1].hyperlink.location, row[4]) for row in sheet[area]}
    assert rows["D13"][0] == "'Budget'!N16" and rows["Row 8 (old file)"][0] == "'Budget'!B11:I11"
    assert (rows["D13"][1].value, rows["D13"][1].data_type) == ("=SUM(D4:D12)", "s")
    assert len(rows) == 5


def testOriginalColorsTurnGreyAndTextStaysReadable(tmp_path):
    for name, price in (("a.xlsx", 1), ("b.xlsx", 2)):
        path = save(tmp_path / name, ("S", [["Id", "Price"], ["x", price], ["y", 5]]))
        book = openpyxl.load_workbook(path)
        for cell in (book["S"]["A1"], book["S"]["B2"], book["S"]["B3"]):
            cell.fill, cell.font = PatternFill("solid", fgColor="006100"), Font(color="FFFFFF")

        book.save(path)

    for half in halves(compared(tmp_path, tmp_path / "a.xlsx", tmp_path / "b.xlsx")["S"]):
        grey = half["A1"].fill.fgColor.rgb[-6:]
        assert grey[:2] == grey[2:4] == grey[4:] and half["A1"].font.color.rgb[-6:] == "FFFFFF"
        assert look(half["B2"]) in (OLD_CELL, NEW_CELL) and half["B2"].font.color.rgb[-6:] != "FFFFFF"
        assert not look(half["B3"])


def testLayoutIsKeptAndHiddenChangesAreShown(tmp_path):
    for name, price in (("a.xlsx", 1), ("b.xlsx", 2)):
        rows = [["Title"], ["Id", "Price", "Note"], ["x", 5, "n"], ["y", price, "m"], ["z", 6, "o"]]
        path = save(tmp_path / name, ("S", rows if name == "b.xlsx" else [*rows[:3], ["gone", 9, "g"], *rows[3:]]))
        book = openpyxl.load_workbook(path)
        sheet = book["S"]
        sheet.merge_cells("A1:C1")
        sheet.column_dimensions["B"].width = 33
        sheet.column_dimensions["B"].hidden = sheet.column_dimensions["C"].hidden = True
        sheet.row_dimensions[3].hidden = True
        book.save(path)

    sheet = compared(tmp_path, tmp_path / "a.xlsx", tmp_path / "b.xlsx")["S"]
    assert sorted(str(m) for m in sheet.merged_cells.ranges) == ["B3:D3", "F3:H3"]
    for price, note in ("CD", "GH"):
        assert sheet.column_dimensions[price].width >= 33 and not sheet.column_dimensions[price].hidden
        assert sheet.column_dimensions[note].hidden

    assert sheet.row_dimensions[5].hidden and not sheet.row_dimensions[7].hidden


@pytest.mark.parametrize("kind", ["csv", "tsv", "txt"])
def testTextFiles(tmp_path, kind):
    book = compared(tmp_path, SAMPLES / f"employees_old.{kind}", SAMPLES / f"employees_new.{kind}")
    old, _ = halves(book.worksheets[1])
    assert old["A9"].value == 1008 and look(old["A9"]) == REMOVED
    assert isinstance(old["D2"].value, datetime) and old["D2"].number_format == "yyyy-mm-dd"


def testCodesKeepTheirZerosNextToACsv(tmp_path):
    (tmp_path / "a.csv").write_text("Id,Stock\n00815,5\n00816,6\n00817,7\n")
    b = save(tmp_path / "b.xlsx", ("S", [["Id", "Stock"], ["00815", 5], ["00816", 9], ["00817", 7]]))
    _, new = halves(compared(tmp_path, tmp_path / "a.csv", b)["S"])
    assert new["A2"].value == "00815" and looks(new) == {"A3": NEW_ROW, "B3": NEW_CELL}


def testUnchangedRowsCanBeHidden(tmp_path):
    rows = [["Id", "Sum"], *[[f"x{i}", i] for i in range(40)]]
    a = save(tmp_path / "a.xlsx", ("S", rows))
    b = save(tmp_path / "b.xlsx", ("S", [*rows[:21], ["x20", 999], *rows[22:]]))
    sheet = compared(tmp_path, a, b)["S"]
    kept = [r - TOP for r in range(TOP + 1, sheet.max_row + 1) if not sheet.row_dimensions[r].outlineLevel]
    assert kept == [1, 22]
    # Also in a short sheet: the title and header stay, and so do results that changed
    sheet = compared(tmp_path, SAMPLES / "budget_old.xlsx", SAMPLES / "budget_new.xlsx")["Budget"]
    hidden = [sheet.cell(r, 2).value for r in range(TOP + 1, sheet.max_row + 1) if sheet.row_dimensions[r].outlineLevel]
    assert hidden == ["Rent", "Software", "Insurance", "Utilities", "Office supplies", "Consulting", "Phone"]


def testLargeSheetsLeaveOutUnchangedRows(tmp_path, monkeypatch):
    monkeypatch.setattr(sidebyside, "MAX_CELLS", 100)
    rows = [["Id", "Sum"], *[[f"x{i}", i] for i in range(500)]]
    a = save(tmp_path / "a.xlsx", ("S", rows))
    b = save(tmp_path / "b.xlsx", ("S", [*rows[:301], ["x300", 999], *rows[302:]]))
    book = compared(tmp_path, a, b)
    sheet = book["S"]
    shown = [sheet.cell(r, 1).value or sheet.cell(r, 2).value for r in range(TOP + 1, sheet.max_row + 1)]
    assert shown == [1, "297 more rows, not shown", *range(299, 306), "196 more rows, not shown"]
    link = next(c.hyperlink.location for row in book["Changes"].iter_rows() for c in row if c.hyperlink)
    assert sheet[link.split("!")[1]].value == 999
    everything = save(tmp_path / "c.xlsx", ("S", [["Id", "Sum"], *[[f"x{i}", i + 0.5] for i in range(500)]]))
    assert compared(tmp_path, a, everything)["S"].max_row < 40


def testWideSheetsSplitTheWindow(tmp_path):
    heads = [f"Column {i}" for i in range(60)]
    a = save(tmp_path / "a.xlsx", ("S", [heads, *[[f"r{r}c{c}" for c in range(60)] for r in range(5)]]))
    book = openpyxl.load_workbook(a)
    book["S"]["AZ4"] = "edited"
    book.save(tmp_path / "b.xlsx")
    pane = compared(tmp_path, a, tmp_path / "b.xlsx")["S"].sheet_view.pane
    assert pane.state == "split" and pane.xSplit and pane.topLeftCell == "BJ4"


def testACellInTheVeryLastColumn(tmp_path):
    for name, value in (("a.xlsx", 1), ("b.xlsx", 2)):
        path = save(tmp_path / name, ("S", [["Id", "Sum"], ["x", value], ["y", 5]]))
        book = openpyxl.load_workbook(path)
        book["S"].cell(2, column_index_from_string("XFD"), value)
        book.save(path)

    sheet = compared(tmp_path, tmp_path / "a.xlsx", tmp_path / "b.xlsx")["S"]
    assert sheet.max_column <= 16_384 and look(sheet["C4"]) == OLD_CELL


def testFileNamesFitAboveNarrowSheets(tmp_path):
    a = save(tmp_path / "a file with a rather long name, old.xlsx", ("S", [["Id", "Sum"], ["x", 1]]))
    b = save(tmp_path / "b.xlsx", ("S", [["Id", "Sum"], ["x", 2]]))
    sheet = compared(tmp_path, a, b)["S"]
    assert sum(sheet.column_dimensions[c].width for c in "BC") > len(sheet["B1"].value)


def testNoChangesAndNoOverwriting(tmp_path, monkeypatch, capsys):
    a = save(tmp_path / "a.xlsx", ("S", [["Id", "Sum"], ["x", 1]]))
    b = save(tmp_path / "b.xlsx", ("S", [["Id", "Sum"], ["x", 2]]))
    opened = []
    monkeypatch.setattr("diff4xlsx.cli.openFile", opened.append)
    assert main([str(a), str(a), "--open"]) == 0 and not opened
    for _ in range(2):
        assert main([str(a), str(b), "--open"]) == 1

    assert [p.name for p in opened] == ["b - compared.xlsx", "b - compared (2).xlsx"]
    with pytest.raises(SystemExit):
        main([str(a)])
