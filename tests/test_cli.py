"""The command itself: exit codes, messages and the Excel report."""

import json

import openpyxl
import pytest

from diff4xlsx.cli import main


@pytest.fixture
def files(tmp_path):
    def save(name, rows):
        book = openpyxl.Workbook()
        for row in rows:
            book.active.append(row)

        path = tmp_path / name
        book.save(path)

        return str(path)

    old = save("old.xlsx", [["Item", "Price"], ["Pen", 2], ["Pad", 3], ["Total", "=SUM(B2:B3)"]])
    new = save("new.xlsx", [["Item", "Price"], ["Pen", 2], ["Pad", 4], ["Total", 5]])

    return old, new


def testDifferences(files, capsys):
    assert main([*files]) == 1
    out = capsys.readouterr().out
    assert "Pad, Price" in out
    assert "=SUM(B2:B3)  ->  5" in out
    assert "2 changes." in out


def testNoDifferences(files, capsys):
    assert main([files[0], files[0]]) == 0
    assert "No differences found." in capsys.readouterr().out


def testJson(files, capsys):
    assert main([*files, "--json"]) == 1
    found = json.loads(capsys.readouterr().out)
    assert [(c["kind"], c["cell"], c["warning"]) for c in found] == [
        ("value_changed", "B3", False), ("formula_replaced", "B4", True),
    ]


def testExcelReportShowsFormulasAsText(files, tmp_path):
    report = tmp_path / "report.xlsx"
    assert main([*files, "-o", str(report)]) == 1
    rows = list(openpyxl.load_workbook(report)["Changes"].iter_rows())
    before = next(row for row in rows if row[1].value == "B4")[4]
    assert (before.value, before.data_type) == ("=SUM(B2:B3)", "s")


def testErrorsAreExplained(files, tmp_path, capsys):
    old, new = files
    fake = tmp_path / "fake.xlsx"
    fake.write_text("not a spreadsheet")
    legacy = tmp_path / "legacy.xls"
    legacy.write_bytes(b"")
    for args, message in [
        ([old, str(tmp_path / "missing.xlsx")], "File not found"),
        ([old, str(fake)], "damaged or not a spreadsheet"),
        ([str(legacy), new], "is empty"),
        ([old, new, "-o", new], "can't overwrite"),
        ([old, new, "-o", "report.pdf"], "must end in .xlsx"),
        ([old, new, "--key", "Nope"], 'No sheet has a column called "Nope"'),
        ([old, new, "-o", str(tmp_path / "no" / "r.xlsx")], "Can't write"),
    ]:
        assert main(args) == 2
        assert message in capsys.readouterr().err

    assert openpyxl.load_workbook(new).active["B3"].value == 4
