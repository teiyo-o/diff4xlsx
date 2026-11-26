"""Open any file that holds a spreadsheet.

The type is recognized by the content, because names lie: many programs export
a web page or plain text and call it .xls, and Excel opens those too.
"""

from __future__ import annotations

import io
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any

import olefile
import openpyxl
from python_calamine import CalamineWorkbook, SheetTypeEnum

from .model import Cell, LoadError, Sheet, Workbook
from .text_formats import decode, readHtml, readText
from .xml_formats import readOds, readXml2003

__all__ = ["Cell", "LoadError", "Sheet", "Workbook", "loadWorkbook", "readFile", "load_workbook", "read_file"]

# These can't be text inside. If they seem to be, the file is damaged.
_ALWAYS_BINARY = {".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xlam", ".ods"}


def readFile(path: str | Path) -> bytes:
    if Path(path).is_dir():
        raise LoadError(f"{path} is a folder, not a file.")

    try:
        return Path(path).read_bytes()
    except FileNotFoundError as error:
        raise LoadError(f"File not found: {path}") from error
    except OSError as error:
        raise LoadError(f"{path} can't be read: {error.strerror}") from error


def loadWorkbook(path: str | Path) -> Workbook:
    path = Path(path)
    data = readFile(path)
    if not data:
        raise LoadError(f"{path.name} is empty.")

    kind = _recognize(path, data)
    try:
        return Workbook(kind, _READERS[kind](data, path.stem))
    except LoadError:
        raise
    except Exception as error:  # damaged files fail in many ways
        raise LoadError(f"{path.name} can't be read: {error}") from error


def _recognize(path: Path, data: bytes) -> str:
    not_a_file = LoadError(f"{path.name} is damaged or not a spreadsheet.")
    locked = LoadError(
        f"{path.name} is protected with a password. Save a copy without one and compare that."
    )
    if data.startswith(b"PK"):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                names = set(archive.namelist())
                if "content.xml" in names:
                    if b"encryption-data" in archive.read("META-INF/manifest.xml"):
                        raise locked

                    return "ods"
        except (zipfile.BadZipFile, KeyError) as error:
            raise not_a_file from error

        if "xl/workbook.bin" in names:
            return "xlsb"

        if any(name.startswith("xl/") for name in names):
            return "xlsx"

        raise not_a_file

    if data.startswith(olefile.MAGIC):
        try:
            with olefile.OleFileIO(io.BytesIO(data)) as ole:
                if ole.exists("EncryptedPackage"):
                    raise locked

                if not (ole.exists("Workbook") or ole.exists("Book")):
                    raise not_a_file

                stream = ole.openstream("Workbook" if ole.exists("Workbook") else "Book").read(4096)
        except OSError as error:
            raise not_a_file from error

        if _hasPasswordRecord(stream):
            raise locked

        return "xls"

    if path.suffix.lower() in _ALWAYS_BINARY or data.startswith(b"%PDF"):
        raise not_a_file

    text = decode(data[:20_000], cut=len(data) > 20_000)
    if sum(ch < " " and ch not in "\t\r\n\f" for ch in text) > len(text) // 100:
        raise not_a_file

    start = text.lower()
    if "urn:schemas-microsoft-com:office:spreadsheet" in start and "<workbook" in start.replace("ss:", ""):
        return "xml"

    if start.lstrip().startswith("<") and ("<html" in start or "<table" in start):
        return "html"

    if start.lstrip().startswith("<?xml"):
        raise LoadError(f"{path.name} is an XML file, but not one with a spreadsheet in it.")

    if start.startswith("mime-version:"):
        raise LoadError(f"{path.name} is a web archive. Open it in Excel and save it as .xlsx first.")

    return "text"


def _hasPasswordRecord(stream: bytes) -> bool:
    """Look for FILEPASS among the first records of an old .xls file."""
    position = 0
    while position + 4 <= len(stream):
        kind = int.from_bytes(stream[position : position + 2], "little")
        if kind == 0x002F:
            return True

        if kind == 0x0085:  # the list of sheets comes after it
            return False

        position += 4 + int.from_bytes(stream[position + 2 : position + 4], "little")

    return False


# .xlsx and .xlsm


def _readXlsx(data: bytes, name: str) -> list[Sheet]:
    # A file holds each formula and its last calculated result separately,
    # and openpyxl only returns one of them per load.
    formulas = openpyxl.load_workbook(io.BytesIO(data))
    results = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    return [_readXlsxSheet(sheet, results[sheet.title]) for sheet in formulas.worksheets]


def _readXlsxSheet(formula_sheet, result_sheet) -> Sheet:
    sheet = Sheet(formula_sheet.title, source=result_sheet)
    # _cells holds only cells that exist in the file. The public iter_rows() would
    # walk a million empty rows if someone formatted a whole column.
    for (row, col), raw in sorted(formula_sheet._cells.items()):
        value = raw.value
        if value is None or value == "":
            continue

        formula = None
        if raw.data_type == "f":
            formula = _formulaText(value)
            result = result_sheet._cells.get((row, col))
            value = result.value if result is not None else None

        sheet.put(row, col, Cell(value, formula, raw.number_format))

    return sheet


def _formulaText(value: Any) -> str:
    if isinstance(value, str):
        return value

    text = getattr(value, "text", None)  # array formulas are objects, not strings
    if text:
        return text if text.startswith("=") else f"={text}"

    return "=(data table)"


# .xls and .xlsb


def _readBinary(data: bytes, name: str) -> list[Sheet]:
    """Only results: no free library reads the formulas of these formats reliably."""
    book = CalamineWorkbook.from_filelike(io.BytesIO(data))
    sheets = []
    for info in book.sheets_metadata:
        if info.typ != SheetTypeEnum.WorkSheet:  # such as a chart on its own sheet
            continue

        sheet = Sheet(info.name)
        rows = book.get_sheet_by_name(info.name).to_python(skip_empty_area=False)
        for r, row in enumerate(rows, 1):
            for c, value in enumerate(row, 1):
                if isinstance(value, float) and value.is_integer():
                    value = int(value)
                elif isinstance(value, date) and not isinstance(value, datetime):
                    value = datetime(value.year, value.month, value.day)

                sheet.put(r, c, Cell(value, number_format=""))  # the format is not known

        sheets.append(sheet)

    return sheets


_READERS = {
    "xlsx": _readXlsx,
    "xls": _readBinary,
    "xlsb": _readBinary,
    "ods": readOds,
    "xml": readXml2003,
    "html": readHtml,
    "text": readText,
}

# Compatibility with the original loader API.
load_workbook = loadWorkbook
read_file = readFile
