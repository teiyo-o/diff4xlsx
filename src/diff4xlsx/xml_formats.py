"""Read OpenDocument spreadsheets (.ods) and Excel's older XML format, with formulas."""

from __future__ import annotations

import io
import re
import zipfile
from datetime import datetime, timedelta
from typing import Any

from defusedxml.ElementTree import fromstring
from openpyxl.utils import get_column_letter

from .model import Cell, Sheet

_OFFICE = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
_TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
_TEXT = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
_CALC = "{urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0}"
_SS = "{urn:schemas-microsoft-com:office:spreadsheet}"

MAX_REPEAT = 100_000  # of a filled row or cell; empty ones are skipped


# ---------------------------------------------------------------- .ods


def read_ods(data: bytes, name: str) -> list[Sheet]:
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        root = fromstring(archive.read("content.xml"))
    book = root.find(f"{_OFFICE}body/{_OFFICE}spreadsheet")
    return [_read_ods_sheet(table) for table in book.findall(f"{_TABLE}table")]


def _read_ods_sheet(table) -> Sheet:
    sheet = Sheet(table.get(f"{_TABLE}name", ""))
    row = 1
    for element in _ods_rows(table):
        cells, col = [], 1
        for item in element:
            if item.tag not in (f"{_TABLE}table-cell", f"{_TABLE}covered-table-cell"):
                continue
            repeat = int(item.get(f"{_TABLE}number-columns-repeated", 1))
            cell = _read_ods_cell(item)
            if cell is not None:
                cells += [(col + i, cell) for i in range(min(repeat, MAX_REPEAT))]
            col += repeat
        repeat = int(element.get(f"{_TABLE}number-rows-repeated", 1))
        if cells:
            for r in range(row, row + min(repeat, MAX_REPEAT)):
                for c, cell in cells:
                    sheet.put(r, c, cell)
        row += repeat
    return sheet


def _ods_rows(parent):
    for item in parent:
        if item.tag == f"{_TABLE}table-row":
            yield item
        elif item.tag in {
            f"{_TABLE}{part}" for part in ("table-header-rows", "table-rows", "table-row-group")
        }:
            yield from _ods_rows(item)


def _read_ods_cell(item) -> Cell | None:
    formula = item.get(f"{_TABLE}formula")
    kind = item.get(f"{_OFFICE}value-type")
    text = "\n".join(_ods_text(p) for p in item.findall(f"{_TEXT}p"))
    number_format = "General"
    value: Any = text
    if item.get(f"{_CALC}value-type") == "error":
        pass  # the text says which error
    elif kind in ("float", "percentage", "currency"):
        value = _number(item.get(f"{_OFFICE}value"))
        number_format = {"percentage": "0%", "currency": "#,##0.00"}.get(kind, "General")
    elif kind == "date":
        value = _date(item.get(f"{_OFFICE}date-value")) or text
    elif kind == "time":
        value = _duration(item.get(f"{_OFFICE}time-value")) or text
    elif kind == "boolean":
        value = item.get(f"{_OFFICE}boolean-value") == "true"
    elif item.get(f"{_OFFICE}string-value") is not None:
        value = item.get(f"{_OFFICE}string-value")
    if formula and not (kind == "boolean" and re.fullmatch(r"\w+:=(TRUE|FALSE)\(\)", formula)):
        # LibreOffice writes a typed TRUE as =TRUE(), so that isn't a formula.
        return Cell(value, ods_formula(formula), number_format)
    return Cell(value, None, number_format) if value != "" else None


def _ods_text(element) -> str:
    """Text of a paragraph. Repeated spaces, tabs and line breaks are elements."""
    parts = [element.text or ""]
    for child in element:
        if child.tag == f"{_TEXT}s":
            parts.append(" " * int(child.get(f"{_TEXT}c", 1)))
        elif child.tag == f"{_TEXT}tab":
            parts.append("\t")
        elif child.tag == f"{_TEXT}line-break":
            parts.append("\n")
        else:
            parts.append(_ods_text(child))
        parts.append(child.tail or "")
    return "".join(parts)


_ODS_PIECES = re.compile(r'#[A-Za-z]+(?:/[0Aa])?[!?]?|"(?:[^"]|"")*"|\[[^\]]*\]|[;|~!]')
_ODS_END = re.compile(r"(?:\$?('(?:[^']|'')+'|[^.':]+))?\.([^:]+)")


# Between arguments, rows of a {list}, joined ranges and the overlap of ranges
_ODS_SIGNS = {";": ",", "|": ";", "~": ",", "!": " "}


def ods_formula(text: str) -> str:
    """Turn of:=SUM([.B2:.B9];1) into =SUM(B2:B9,1)."""

    def convert(match):
        piece = match[0]
        if piece in _ODS_SIGNS:
            return _ODS_SIGNS[piece]
        if piece[0] in '"#':
            return piece
        ends = _ODS_END.findall(piece[1:-1])
        if not ends or "#" in ends[0][0]:  # another file, or a lost reference
            return piece[1:-1]
        first, last = ends[0][0], ends[-1][0]
        if last and last != first:  # the same cells on several sheets
            names = f"{first.strip(chr(39))}:{last.strip(chr(39))}"
            first = names if re.fullmatch(r"[\w:]+", names) else f"'{names}'"
        sheet = f"{first}!" if first else ""
        return sheet + ":".join(address for _, address in ends)

    body = re.sub(r"^\w+:", "", text)
    return _ODS_PIECES.sub(convert, body)


# ---------------------------------------------------------------- Excel XML 2003


def read_xml_2003(data: bytes, name: str) -> list[Sheet]:
    root = fromstring(data)
    return [_read_xml_sheet(sheet) for sheet in root.findall(f"{_SS}Worksheet")]


def _read_xml_sheet(element) -> Sheet:
    sheet = Sheet(element.get(f"{_SS}Name", ""))
    row = 0
    for line in element.iterfind(f"{_SS}Table/{_SS}Row"):
        row = int(line.get(f"{_SS}Index", row + 1))
        col = 0
        for item in line.findall(f"{_SS}Cell"):
            col = int(item.get(f"{_SS}Index", col + 1))
            data = item.find(f"{_SS}Data")
            formula = item.get(f"{_SS}Formula")
            if formula:
                formula = ods_formula(formula) if formula.startswith("of:") else a1_formula(formula, row, col)
            value = _xml_value(data) if data is not None else None
            sheet.put(row, col, Cell(value, formula))
            col += int(item.get(f"{_SS}MergeAcross", 0))
        row += int(line.get(f"{_SS}Span", 0))
    return sheet


def _xml_value(data) -> Any:
    text = "".join(data.itertext())
    kind = data.get(f"{_SS}Type")
    if kind == "Number":
        return _number(text)
    if kind == "DateTime":
        return _date(text) or text
    if kind == "Boolean":
        return text.strip() in ("1", "true")
    return text


_R1C1 = re.compile(
    r"""("(?:[^"]|"")*"|'(?:[^']|'')*')|(?<![\w.])R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?![\w(.!])"""
)


def a1_formula(formula: str, row: int, col: int) -> str:
    """Turn =R[-1]C+R2C1, which counts from the cell itself, into =B4+$A$2."""

    def convert(match):
        if match[1]:
            return match[1]
        places = []
        for part, own in ((match[3], col), (match[2], row)):
            if part and part[0] != "[":
                places.append(("$", int(part)))
            else:
                places.append(("", own + int(part[1:-1]) if part else own))
        if min(place for _, place in places) < 1:
            return match[0]
        (fix_col, c), (fix_row, r) = places
        return f"{fix_col}{get_column_letter(c)}{fix_row}{r}"

    return _R1C1.sub(convert, formula)


# ---------------------------------------------------------------- values


def _number(text: str) -> int | float:
    value = float(text)
    return int(value) if value.is_integer() and abs(value) < 1e15 else value


def _date(text: str | None) -> datetime | None:
    try:
        return datetime.fromisoformat(text or "").replace(tzinfo=None)
    except ValueError:
        return None


def _duration(text: str | None) -> timedelta | None:
    match = re.fullmatch(r"PT(\d+)H(\d+)M(\d+(?:\.\d+)?)S", text or "")
    if not match:
        return None
    return timedelta(hours=int(match[1]), minutes=int(match[2]), seconds=float(match[3]))
