"""Macros: reading them from Excel files and comparing them."""

import struct
import zipfile
from pathlib import Path

import openpyxl
import pytest

from diff4xlsx.cli import main
from diff4xlsx.macros import compare_macros
from diff4xlsx.vba import decompress, load_macros

SAMPLES = Path(__file__).parents[1] / "samples"

CODE = """Option Explicit
Const Rate = 0.19

Sub AddTax()
    Dim r As Long
    For r = 2 To 50
        Cells(r, 3).Value = Cells(r, 2).Value * Rate
    Next r
End Sub

' Empties the sheet
Sub ClearAll()
    Range("A2:C50").ClearContents
End Sub
"""


def diff(old, new):
    changes = compare_macros({"Module1": old}, {"Module1": new})
    return [(c.kind, c.cell, c.where, c.before.strip(), c.after.strip()) for c in changes]


# ---------------------------------------------------------------- comparing


def test_same_code():
    assert diff(CODE, CODE) == []


def test_changed_line():
    assert diff(CODE, CODE.replace("50\n", "500\n")) == [
        ("macro_changed", "Line 6", "Sub AddTax", "For r = 2 To 50", "For r = 2 To 500")
    ]


def test_code_outside_macros():
    assert diff(CODE, CODE.replace("0.19", "0.21")) == [
        ("macro_code_changed", "Line 2", "", "Const Rate = 0.19", "Const Rate = 0.21")
    ]


@pytest.mark.parametrize(
    "before, after, reported",
    [
        ("Dim r As Long", "dim R as long", False),  # the editor changes capitals by itself
        ("    Next r", "\n  Next   r", False),  # spacing
        ('"A2:C50"', '"a2:c50"', True),  # quoted text counts
        ("' Empties the sheet", "' EMPTIES the sheet", True),  # and so do comments
    ],
)
def test_capitals_and_spacing(before, after, reported):
    assert bool(diff(CODE, CODE.replace(before, after))) is reported


def test_added_and_removed_macros_keep_their_comments():
    first, last = CODE.split("' Empties")
    last = "' Empties" + last
    assert diff(CODE, first) == [("macro_removed", "Line 11", "Sub ClearAll", last.strip(), "")]
    assert diff(first, CODE) == [("macro_added", "Line 11", "Sub ClearAll", "", last.strip())]


def test_moved_macro_is_not_a_change():
    head, body = CODE.split("Sub AddTax")
    tax, clear = ("Sub AddTax" + body).split("' Empties")
    assert diff(CODE, f"{head}' Empties{clear}\n{tax}") == []


def test_renamed_macro_is_one_change():
    assert diff(CODE, CODE.replace("Sub AddTax", "Sub AddVat")) == [
        ("macro_changed", "Line 4", "Sub AddVat", "Sub AddTax()", "Sub AddVat()")
    ]


@pytest.mark.parametrize("name", ["Workbook_Open", "Auto_Open", "Worksheet_Change"])
def test_macro_that_runs_by_itself_is_a_warning(name):
    changes = compare_macros({}, {"ThisWorkbook": f"Private Sub {name}()\nBeep\nEnd Sub"})
    assert [(c.kind, c.warning) for c in changes] == [("macro_autorun", True)]


def test_properties_with_the_same_name_are_kept_apart():
    code = "Property Get Size()\nSize = 1\nEnd Property\nProperty Let Size(v)\nx = v\nEnd Property"
    found = diff(code, code.replace("x = v", "x = v + 1"))
    assert [f[:3] for f in found] == [("macro_changed", "Line 5", "Property Let Size")]


def test_modules():
    assert compare_macros({}, {"Sheet2": "Option Explicit\n"}) == []  # comes with a new sheet
    renamed = compare_macros({"Module1": CODE}, {"Taxes": CODE})
    assert [(c.kind, c.before, c.after) for c in renamed] == [
        ("macro_module_renamed", "Module1", "Taxes")
    ]


# ---------------------------------------------------------------- reading


def test_decompress_example_from_the_specification():
    # [MS-OVBA] 3.2.2, "Normal compression example"
    data = bytes.fromhex(
        "012FB000236161616263646582660070616768696A013808616B6C00306D6E6F70"
        "06710270041072737475761077 78797A003C".replace(" ", "")
    )
    assert decompress(data) == b"#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa"


def _raw_chunk(data):
    """An uncompressed chunk, which the format allows. Always 4096 bytes."""
    return b"\x01" + struct.pack("<H", 0x3FFF) + data.ljust(4096, b"\0")


def _literals(data):
    """Compressed data that happens to contain no repetitions."""
    out = b"\x01"
    for start in range(0, len(data), 3600):
        part = data[start : start + 3600]
        body = b"".join(b"\0" + part[i : i + 8] for i in range(0, len(part), 8))
        out += struct.pack("<H", 0xB000 | len(body) - 1) + body
    return out


def make_project(modules):
    """A small vbaProject.bin with the streams that hold code."""
    def record(kind, value):
        return struct.pack("<HI", kind, len(value)) + value

    info = record(0x0003, struct.pack("<H", 1252))
    info += struct.pack("<HIIH", 0x0009, 4, 1, 1)  # the version record with the wrong size
    streams = []
    for name, code in modules.items():
        raw = name.encode("cp1252")
        info += record(0x0019, raw) + record(0x0047, name.encode("utf-16-le"))
        info += record(0x001A, raw) + record(0x0032, name.encode("utf-16-le"))
        info += record(0x0031, struct.pack("<I", 4096)) + record(0x002B, b"")
        source = f'Attribute VB_Name = "{name}"\n{code}'.replace("\n", "\r\n").encode("cp1252")
        streams.append((name, b"\xAA" * 4096 + _literals(source)))
    info += record(0x0010, b"")
    streams.insert(0, ("dir", _raw_chunk(info)))
    return _ole_file("VBA", streams)


def _ole_file(folder, streams):
    """The container format of old Office files, with one folder."""
    free, end = 0xFFFFFFFF, 0xFFFFFFFE
    entries = [("Root Entry", 5, free, 1, end, 0), (folder, 1, free, 2, 0, 0)]
    fat, body = [], b""
    for number, (name, data) in enumerate(streams, 2):
        start, count = len(fat), -(-len(data) // 512)
        fat += [*range(start + 1, start + count), end]
        body += data.ljust(count * 512, b"\0")
        following = number + 1 if number < len(streams) + 1 else free
        entries.append((name, 2, following, free, start, len(data)))
    directory = b""
    for name, kind, right, child, start, size in entries:
        raw = (name + "\0").encode("utf-16-le")
        directory += raw.ljust(64, b"\0") + struct.pack(
            "<HBBIII16sIQQIQ", len(raw), kind, 1, free, right, child, b"", 0, 0, 0, start, size
        )
    directory_start, count = len(fat), -(-len(directory) // 512)
    fat += [*range(directory_start + 1, directory_start + count), end]
    body += directory.ljust(count * 512, b"\0")
    fat_start = len(fat)
    fat.append(0xFFFFFFFD)
    assert len(fat) <= 128  # one sector of 512 bytes is enough for the tests
    body += struct.pack("<128I", *fat, *[free] * (128 - len(fat)))
    header = bytes.fromhex("D0CF11E0A1B11AE1") + bytes(16)
    header += struct.pack("<HHHHH6sIIIIIIIII", 0x3E, 3, 0xFFFE, 9, 6, b"", 0, 1, directory_start, 0, 4096, end, 0, end, 0)
    return header + struct.pack("<109I", fat_start, *[free] * 108) + body


@pytest.fixture
def workbook(tmp_path):
    def save(name, modules, price=2):
        path = tmp_path / name
        book = openpyxl.Workbook()
        for row in (["Item", "Price"], ["Pen", price], ["Pad", 3]):
            book.active.append(row)
        book.save(path)
        if modules:
            with zipfile.ZipFile(path, "a") as archive:
                archive.writestr("xl/vbaProject.bin", make_project(modules))
        return str(path)

    return save


def test_reads_modules_from_a_workbook(workbook):
    path = workbook("a.xlsm", {"Module1": CODE, "Prüfung": "Sub Ä()\n' é\nEnd Sub"})
    assert load_macros(path) == {"Module1": CODE.rstrip("\n"), "Prüfung": "Sub Ä()\n' é\nEnd Sub"}


def test_workbook_with_changed_cell_and_macro(workbook, capsys):
    old = workbook("old.xlsm", {"Module1": CODE})
    new = workbook("new.xlsm", {"Module1": CODE.replace("0.19", "0.21")}, price=5)
    assert main([old, new]) == 1
    out = capsys.readouterr().out
    assert 'Sheet "Sheet"' in out and "2  ->  5" in out
    assert 'Macros in "Module1"' in out and "+ Const Rate = 0.21" in out
    assert "2 changes." in out
    assert main([old, old]) == 0


def test_macros_added_to_a_plain_workbook(workbook, capsys):
    assert main([workbook("old.xlsx", {}), workbook("new.xlsm", {"Module1": CODE})]) == 1
    assert capsys.readouterr().out.count("Macro added") == 2


def test_add_ins_compare_macros_only(workbook, capsys):
    old = workbook("old.xlam", {"Module1": CODE})
    new = workbook("new.xlam", {"Module1": CODE.replace("0.19", "0.21")})
    assert main([old, new]) == 1
    captured = capsys.readouterr()
    assert "1 change." in captured.out and "only the macros" in captured.err


def test_damaged_macros_are_explained(workbook, capsys):
    path = workbook("a.xlsx", {})
    with zipfile.ZipFile(path, "a") as archive:
        archive.writestr("xl/vbaProject.bin", b"nonsense")
    assert main([path, path]) == 2
    assert "The macros in a.xlsx can't be read" in capsys.readouterr().err


def test_exported_files(tmp_path, capsys):
    report = tmp_path / "report.xlsx"
    old, new = str(SAMPLES / "macros_old.bas"), str(SAMPLES / "macros_new.bas")
    assert main([old, new, "-o", str(report)]) == 1
    rows = list(openpyxl.load_workbook(report)["Changes"].values)[1:]
    assert [(row[1], row[2], row[3]) for row in rows] == [
        ("Line 3", None, "Code outside macros changed"),
        ("Line 8", "Sub AddTax", "Macro changed"),
        ("Line 13", "Sub ClearSheet", "Macro removed"),
        ("Line 17", "Sub PrintInvoices", "Macro added"),
        ("Line 24", "Sub Auto_Open", "Macro added that can run by itself"),
    ]
    assert main([old, old]) == 0
    assert main([old, str(report)]) == 2
    assert "not one of each" in capsys.readouterr().err


def test_class_file_header_is_skipped(tmp_path):
    text = 'VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\nAttribute VB_Name = "Box"\nSub A()\nEnd Sub\n'
    old, new = tmp_path / "a.cls", tmp_path / "b.cls"
    old.write_text(text)
    new.write_text(text.replace("End Sub", "Beep\nEnd Sub"))
    assert main([str(old), str(new)]) == 1
