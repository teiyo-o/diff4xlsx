"""Every file format that can be read, and how files of different formats compare.

LibreOffice converted the budget sample to .ods (in samples) and .xls (in tests/files).
"""

import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl
import pytest

from diff4xlsx import compare_workbooks, load_workbook
from diff4xlsx.cli import main
from diff4xlsx.display import looks_the_same
from diff4xlsx.model import Cell
from diff4xlsx.text_formats import find_delimiter, typed
from diff4xlsx.xml_formats import a1_formula, ods_formula

FILES = Path(__file__).parent / "files"
SAMPLES = Path(__file__).parents[1] / "samples"


def write(folder, name, content, encoding="utf-8"):
    path = folder / name
    path.write_bytes(content if isinstance(content, bytes) else content.encode(encoding))
    return path


def values(path):
    """All cells of the first sheet, as lists without the empty ones."""
    sheet = next(iter(load_workbook(path).values()))
    return [[c.value for c in cells.values()] for cells in sheet.rows.values()]


def diff(old, new):
    changes = compare_workbooks(load_workbook(old), load_workbook(new))
    return [(c.kind, c.cell) for c in changes if not c.knock_on]


# ---------------------------------------------------------------- converted files


@pytest.mark.parametrize("version", ["old", "new"])
@pytest.mark.parametrize("suffix", ["xls", "ods"])
def test_converted_file_equals_the_original(version, suffix):
    folder = SAMPLES if suffix == "ods" else FILES
    assert diff(SAMPLES / f"budget_{version}.xlsx", folder / f"budget_{version}.{suffix}") == []


@pytest.mark.parametrize("old", ["xlsx", "xml", "ods"])
@pytest.mark.parametrize("new", ["xlsx", "xml", "ods"])
def test_types_with_formulas_find_the_same_changes(old, new):
    found = diff(SAMPLES / f"budget_old.{old}", SAMPLES / f"budget_new.{new}")
    assert sorted(found) == [
        ("formula_replaced", "D13"), ("row_added", "Row 7"), ("row_removed", "Row 8"),
        ("value_changed", "B4"), ("value_changed", "D5"),
    ]


@pytest.mark.parametrize("old", ["xlsx", "csv", "tsv", "txt"])
@pytest.mark.parametrize("new", ["csv", "tsv", "txt"])
def test_text_types_find_the_same_changes(old, new):
    found = diff(SAMPLES / f"employees_old.{old}", SAMPLES / f"employees_new.{new}")
    assert sorted(found) == [
        ("row_added", "Row 12"), ("row_removed", "Row 9"),
        ("value_changed", "C4"), ("value_changed", "E13"), ("value_changed", "E7"),
    ]


def test_xls_compares_results_and_says_so(capsys):
    assert main([str(FILES / "budget_old.xls"), str(FILES / "budget_new.xls")]) == 1
    captured = capsys.readouterr()
    assert "the formulas in budget_old.xls can't be read" in captured.err
    assert "Row added  (Training)" in captured.out
    assert "Marketing, Mar" in captured.out


# ---------------------------------------------------------------- text


@pytest.mark.parametrize(
    "text, value",
    [
        ("12", 12), ("-3.50", -3.5), (" 7 ", 7), ("0", 0), ("TRUE", True),
        ("17938.333333333332", 17938.333333333332), ("2026-03-04", datetime(2026, 3, 4)), ("2026-03-04 10:30", datetime(2026, 3, 4, 10, 30)),
        # Codes, and values that mean different things in different countries, stay text.
        ("00123", "00123"), ("1234567890123456", "1234567890123456"), ("1,234", "1,234"),
        ("03/04/2026", "03/04/2026"), ("2026-13-45", "2026-13-45"), ("1e5", "1e5"), ("", ""),
    ],
)
def test_typed(text, value):
    assert typed(text) == value and type(typed(text)) is type(value)


@pytest.mark.parametrize(
    "text, delimiter",
    [
        ("a,b\n1,2\n", ","), ("a;b\n1,5;2,5\n3,5;4,5\n", ";"), ("a\tb\n1\t2\n", "\t"), ("a|b\n1|2\n", "|"),
        ("Name,Note\nx,one; two\ny,three\nz,four\n", ","), ("just\nlines\n", None), ('"a;b",c\n"d;e",f\n', ","),
    ],
)
def test_find_delimiter(text, delimiter):
    assert find_delimiter(text) == delimiter


@pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "utf-16", "utf-16-le", "cp1252"])
def test_encodings(tmp_path, encoding):
    path = write(tmp_path, "a.csv", "Café;Preis\nTée;5\n", encoding)
    assert values(path) == [["Café", "Preis"], ["Tée", 5]]


def test_csv_changes(tmp_path):
    old = write(tmp_path, "march.csv", 'Code,Name,Price\n007,"Pen, blue",2.50\n008,Pad,3\n009,Ink,4\n')
    new = write(tmp_path, "april.csv", 'Code,Name,Price\n007,"Pen, blue",2.5\n010,Cap,9\n008,Pad,3.75\n009,Ink,4\n')
    assert diff(old, new) == [("row_added", "Row 3"), ("value_changed", "C4")]


STOCK = "Code,Name,Price\n001,Pen,2.50\n002,Pad,3.00\n003,Ink,9.99\n004,Cap,1.25\n"
GERMAN = STOCK.replace(",", ";").replace(".", ",")
SAP = "-----------\n|Mat |Stk|\n-----------\n|0001|5  |\n|0002|7  |\n|0003|8  |\n-----------\n"


@pytest.mark.parametrize(
    "old, new, expected",
    [
        # The same content, saved differently
        (STOCK, STOCK.replace("\n", "\r\n"), []),
        (STOCK, STOCK.replace("\n", "\r"), []),
        (STOCK, STOCK.rstrip("\n"), []),
        (STOCK, "\ufeff" + STOCK, []),
        (STOCK, STOCK.replace("Pen", '"Pen"'), []),
        (STOCK, STOCK.replace("\n", ",,\n"), []),
        (STOCK, STOCK + "\n\n,,\n", []),
        (STOCK, STOCK.replace("003", "\n003"), []),
        # Real changes
        (GERMAN, GERMAN.replace("9,99", "8,99"), [("value_changed", "C4")]),
        ("Stock\nMarch\n\n" + STOCK, "Stock\nApril\n\n" + STOCK, [("value_changed", "A2")]),
        (STOCK, STOCK.replace("001,", "1,"), [("text_as_number", "A2")]),
        ('Id,Note\n1,"a\nb"\n2,c\n3,d\n', 'Id,Note\n1,"a\nX"\n2,c\n3,d\n', [("value_changed", "B2")]),
        ('Id,Name\n1,Tube 3" wide\n2,b\n', 'Id,Name\n1,Tube 4" wide\n2,b\n', [("value_changed", "B2")]),
        ("Id;Sum\n1;100,00-\n2;50,00\n", "Id;Sum\n1;200,00-\n2;50,00\n", [("value_changed", "B2")]),
        (SAP, SAP.replace("7", "9"), [("value_changed", "C5")]),
        ("Id,A,B\n1,a\n2,b,x\n3,c\n", "Id,A,B\n1,a\n2,b,y\n3,c,z\n", [("cell_filled", "C4"), ("value_changed", "C3")]),
        ("Name\nAnn\nBob\nCid\n", "Name\nAnn\nCid\nDee\n", [("row_added", "Row 4"), ("row_removed", "Row 3")]),
        ("N,V\na,1\na,1\nb,2\n", "N,V\na,1\na,1\na,1\nb,2\n", [("row_added", "Row 4")]),
        ("Id,Name\n", "Id,Name\n1,a\n", [("row_added", "Row 2")]),
        ("A,B,C\n1,x,5\n2,y,6\n", "A,C,B\n1,5,x\n2,6,y\n", [("columns_reordered", "")]),
    ],
)
def test_messy_text_files(tmp_path, old, new, expected):
    assert sorted(diff(write(tmp_path, "old.txt", old), write(tmp_path, "new.txt", new))) == expected


def test_code_stored_as_text_in_the_workbook(tmp_path):
    book = openpyxl.Workbook()
    for row in (["Material", "Stock"], ["62568", 5], ["47030", 6], ["00815", 7]):
        book.active.append(row)
    book.save(tmp_path / "a.xlsx")
    export = write(tmp_path, "b.csv", "Material,Stock\n62568,5\n47030,9\n00815,7\n")
    assert diff(tmp_path / "a.xlsx", export) == [("value_changed", "B3")]


def test_csv_with_another_delimiter_is_not_a_change(tmp_path):
    old = write(tmp_path, "a.csv", "Code,Name\n1,Pen\n2,Pad\n")
    new = write(tmp_path, "b.txt", "sep=|\nCode|Name\n1|Pen\n2|Pad\n")
    assert diff(old, new) == []


def test_csv_is_compared_with_the_most_similar_sheet(tmp_path, capsys):
    lines = ["Item,Value", "Total spend,107630", "Average per month,17938.333333333332", "Approved by,Somebody"]
    path = write(tmp_path, "export.csv", "\n".join(lines))
    assert main([str(SAMPLES / "budget_old.xlsx"), str(path)]) == 1
    captured = capsys.readouterr()
    assert 'only the most similar sheet, "Summary"' in captured.err
    assert "export.csv has no formulas" in captured.err
    assert "Office manager  ->  Somebody" in captured.out and "1 change." in captured.out


@pytest.mark.parametrize(
    "value, number_format, shown, same",
    [
        (58000, "#,##0", "58,000", True), (58000, "#,##0", "58.000", True), (58000, "#,##0", "58 000", True),
        (58000, "#,##0", "58,001", False), (58, "#,##0", "58,000", False), (58000, "#,##0", "-58,000", False),
        (1234.5, "#,##0.00", "1,234.50", True), (1234.5, "#,##0.00", "1.234,50", True),
        (1234.5, "#,##0.00", "1,234.51", False), (17938.333, "#,##0", 17938, True), (17938.7, "#,##0", 17938, False),
        (17938.3333333, "General", 17938.33333, True), (2.5, "General", 2.4, False), (2.5, "General", "2,5", True),
        (1234, "General", "1,234", False), (1234, "", "1,234", True), (1.234, "", "1,234", False),
        (0.125, "0%", "13%", True), (0.125, "0.0%", "12.5%", True), (0.125, "0.0%", "12.6%", False),
        (-5, "#,##0", "(5)", True), (99.9, '"$"#,##0.00', "$99.90", True), (99.9, "0.00", "9990", False),
        (0.004, "0.00", 0, True), (5, "0", "PRD-5", False),
        (datetime(2026, 3, 4), "mm-dd-yy", "3/4/2026", True), (datetime(2026, 3, 4), "", "04.03.26", True),
        (datetime(2026, 3, 4), "", "3/5/2026", False), (True, "General", "1", False),
        ("Pen ", "General", "Pen", True), ("Pen", "General", "Pad", False),
    ],
)
def test_csv_value_written_as_the_cell_looks(value, number_format, shown, same):
    assert looks_the_same(Cell(value, None, number_format), shown) is same


def test_workbook_equals_its_own_formatted_export(tmp_path):
    lines = [
        "SKU;Price in 2024", "SKU-101;31,41", "SKU-102;116,1", "SKU-103;404,1", "SKU-104;80,55",
        "SKU-105;22,05", "SKU-106;67,5", "SKU-107;89,1", "SKU-108;143,1",
    ]
    export = write(tmp_path, "a.csv", "\n".join(lines))
    assert diff(SAMPLES / "price_list_old.xlsx", export) == []
    lines[3] = "SKU-103;405,1"
    export = write(tmp_path, "b.csv", "\n".join(lines))
    assert diff(SAMPLES / "price_list_old.xlsx", export) == [("value_changed", "B4")]


def test_long_codes_are_told_apart(tmp_path):
    codes = [4006381333931 + i for i in range(20)]
    old = write(tmp_path, "a.csv", "EAN,Stock\n" + "".join(f"{c},{c % 7}\n" for c in codes))
    new = write(tmp_path, "b.csv", "EAN,Stock\n" + "".join(f"{c},{c % 7}\n" for c in codes if c != codes[9]))
    assert diff(old, new) == [("row_removed", "Row 11")]


# ---------------------------------------------------------------- web pages


PAGE = """<html><head><style>td {color: red}</style></head><body>
<table><tr><th colspan=2>Stock <b>list</b></th></tr>
<tr><td>Item<td>Count</tr>
<tr><td rowspan="2">Pen&nbsp;</td><td x:num="1234.5">1,234.50</td></tr>
<tr><td>7</td></tr>
<tr><td>Pad<br>large</td><td x:num="46085">2026-03-04</td></tr></table></body></html>"""


def test_html_saved_as_xls(tmp_path):
    path = write(tmp_path, "export.xls", PAGE)
    assert values(path) == [
        ["Stock list"], ["Item", "Count"], ["Pen", 1234.5], [7], ["Pad\nlarge", datetime(2026, 3, 4)],
    ]
    sheet = load_workbook(path)["export"]
    assert sheet.get(4, 2).value == 7  # to the right of the cell that spans two rows


def test_text_saved_as_xls(tmp_path):
    path = write(tmp_path, "sap.xls", "Material\tStock\r\n000123\t5\r\n", "utf-16")
    assert values(path) == [["Material", "Stock"], ["000123", 5]]


# ---------------------------------------------------------------- XML


XML = """<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<Worksheet ss:Name="Costs"><Table>
<Row><Cell><Data ss:Type="String">Item</Data></Cell><Cell><Data ss:Type="String">Cost</Data></Cell></Row>
<Row ss:Index="3"><Cell><Data ss:Type="String">Rent</Data></Cell><Cell><Data ss:Type="Number">800</Data></Cell></Row>
<Row><Cell ss:Index="2" ss:Formula="=SUM(R[-2]C:R[-1]C)"><Data ss:Type="Number">800</Data></Cell></Row>
<Row><Cell><Data ss:Type="DateTime">2026-03-04T00:00:00.000</Data></Cell></Row>
</Table></Worksheet></Workbook>"""


def test_excel_xml(tmp_path):
    sheet = load_workbook(write(tmp_path, "a.xml", XML))["Costs"]
    assert sheet.get(3, 2).value == 800
    assert (sheet.get(4, 2).formula, sheet.get(4, 2).value) == ("=SUM(B2:B3)", 800)
    assert sheet.get(5, 1).value == datetime(2026, 3, 4)


@pytest.mark.parametrize(
    "formula, expected",
    [
        ("=RC[-1]*R2C1", "=B5*$A$2"),
        ('=IF(R[1]C="RC","R1C1",Costs!R1C[1])', '=IF(C6="RC","R1C1",Costs!D1)'.replace("D1", "D$1")),
        ("=ROUND('R C'!RC,2)", "=ROUND('R C'!C5,2)"),
    ],
)
def test_a1_formula(formula, expected):
    assert a1_formula(formula, row=5, col=3) == expected


@pytest.mark.parametrize(
    "formula, expected",
    [
        ("of:=SUM([.B2:.B9];1)", "=SUM(B2:B9,1)"),
        ("of:=[$Budget.H13]/6", "=Budget!H13/6"),
        ("of:=SUM([$Jan.B1:$Mar.B3])", "=SUM(Jan:Mar!B1:B3)"),
        ("of:=SUM([$'My data'.B1:$Other.B3])", "=SUM('My data:Other'!B1:B3)"),
        ("of:=SUM({1;2|3;4})", "=SUM({1,2;3,4})"),
        ("of:=SUM(([.A1:.A3]~[.C1:.C3]))+SUM([.A1:.C3]![.B2:.D5])", "=SUM((A1:A3,C1:C3))+SUM(A1:C3 B2:D5)"),
        ("of:=#REF!+1", "=#REF!+1"),
        ('of:=IF([.A1]="a;[.B1]";[$\'My data\'.$B$2:.$C$3];0)', "=IF(A1=\"a;[.B1]\",'My data'!$B$2:$C$3,0)"),
    ],
)
def test_ods_formula(formula, expected):
    assert ods_formula(formula) == expected


def test_ods_true_and_false_are_not_formulas(tmp_path):
    names = "".join(
        f' xmlns:{short}="urn:oasis:names:tc:opendocument:xmlns:{short}:1.0"' for short in ("office", "table", "text")
    )
    cell = '<table:table-cell table:formula="of:={0}()" office:value-type="boolean" office:boolean-value="{1}"/>'
    content = (
        f"<office:document-content{names}><office:body><office:spreadsheet><table:table table:name='A'>"
        '<table:table-row table:number-rows-repeated="2">' + cell.format("TRUE", "true") + "</table:table-row>"
        '<table:table-row table:number-rows-repeated="1048570"><table:table-cell table:number-columns-repeated="16384"/>'
        "</table:table-row><table:table-row>" + cell.format("TODAY", "false") + "</table:table-row>"
        "</table:table></office:spreadsheet></office:body></office:document-content>"
    )
    path = tmp_path / "a.ods"
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("content.xml", content)
        archive.writestr("META-INF/manifest.xml", "<manifest/>")
    cells = {r: (c[1].value, c[1].formula) for r, c in load_workbook(path)["A"].rows.items()}
    assert cells == {1: (True, None), 2: (True, None), 1048573: (False, "=TODAY()")}


# ---------------------------------------------------------------- problems


def test_problems_are_explained(tmp_path, capsys):
    good = str(SAMPLES / "budget_old.xlsx")
    broken = write(tmp_path, "broken.xlsx", b"PK\x03\x04 cut off")
    other_zip = tmp_path / "photos.zip"
    with zipfile.ZipFile(other_zip, "w") as archive:
        archive.writestr("a.txt", "hello")
    for path, message in [
        (broken, "damaged or not a spreadsheet"),
        (other_zip, "damaged or not a spreadsheet"),
        (write(tmp_path, "a.pdf", b"%PDF-1.7 text"), "damaged or not a spreadsheet"),
        (write(tmp_path, "a.png", bytes(range(256)) * 20), "damaged or not a spreadsheet"),
        (write(tmp_path, "a.xml", "<?xml version='1.0'?><note/>"), "not one with a spreadsheet"),
        (write(tmp_path, "a.csv", b""), "is empty"),
        (tmp_path, "is a folder"),
    ]:
        assert main([good, str(path)]) == 2, path
        assert message in capsys.readouterr().err
