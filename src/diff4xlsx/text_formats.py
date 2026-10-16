"""Read CSV and other delimited text, and tables in web pages."""

from __future__ import annotations

import csv
import io
import re
from collections import Counter
from datetime import datetime
from html.parser import HTMLParser
from typing import Any

from .model import Cell, Sheet

# In order of trust: a comma may just be part of a number or a sentence.
DELIMITERS = "\t;|,"

_NUMBER = re.compile(r"-?(?:0|[1-9]\d*)(?:\.\d+)?")
_DATE = re.compile(r"\d{4}-\d\d-\d\d(?:[ T]\d\d:\d\d(?::\d\d)?)?")


def decode(data: bytes, cut: bool = False) -> str:
    """Decode a text file. `cut` says that the data may end in the middle of a character."""
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16", errors="replace")
    if data[1:200:2].count(0) > len(data[1:200:2]) // 2:
        return data.decode("utf-16-le", errors="replace")
    declared = re.search(rb"""<meta[^>]+charset=["']?([\w-]+)""", data[:2000], re.I)
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError as error:
        if cut and error.start > len(data) - 4:
            return data[: error.start].decode("utf-8-sig")
    try:
        return data.decode(declared[1].decode() if declared else "cp1252", errors="replace")
    except LookupError:
        return data.decode("cp1252", errors="replace")


def typed(text: str) -> Any:
    """Turn text into the number or date it stands for, if there is no doubt.

    Unlike Excel, this keeps 00123 and 16-digit numbers as they are, since those
    are codes, and leaves 1,234 and 03/04/2026 alone, since they are ambiguous.
    """
    short = text.strip()
    if _NUMBER.fullmatch(short) and ("." in short or len(short.lstrip("-")) <= 15):
        return float(short) if "." in short else int(short)
    if _DATE.fullmatch(short):
        try:
            return datetime.fromisoformat(short)
        except ValueError:
            return text
    if short.upper() in ("TRUE", "FALSE"):
        return short.upper() == "TRUE"
    return text


# ---------------------------------------------------------------- delimited text


def read_text(data: bytes, name: str) -> list[Sheet]:
    text = decode(data)
    csv.field_size_limit(2**31 - 1)
    first, _, rest = text.partition("\n")
    declared = re.fullmatch(r"sep=(.)", first.strip("\r"), re.I)  # Excel's own marker
    if declared:
        delimiter, text = declared[1], rest
    else:
        delimiter = find_delimiter(text)
    if delimiter:
        rows = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    else:
        rows = ([line] for line in text.splitlines())
    sheet = Sheet(name)
    for r, row in enumerate(rows, 1):
        for c, value in enumerate(row, 1):
            if value.strip():
                sheet.put(r, c, Cell(typed(value)))
    return [sheet]


def find_delimiter(text: str) -> str | None:
    """The character that splits most lines into the same number of columns."""
    best, best_share = None, 0.0
    for delimiter in DELIMITERS:
        widths = []
        for row in csv.reader(io.StringIO(text, newline=""), delimiter=delimiter):
            if row:
                widths.append(len(row))
            if len(widths) == 100:
                break
        if not widths:
            return None
        width, count = Counter(widths).most_common(1)[0]
        if width > 1 and count / len(widths) > best_share:
            best, best_share = delimiter, count / len(widths)
    return best


# ---------------------------------------------------------------- web pages


def read_html(data: bytes, name: str) -> list[Sheet]:
    parser = _Tables(name)
    parser.feed(decode(data))
    parser.close()
    parser.finish_cell()
    return [parser.sheet]


class _Tables(HTMLParser):
    """Put all tables of a page below each other on one sheet, as Excel does."""

    def __init__(self, name: str):
        super().__init__()
        self.sheet = Sheet(name)
        self.depth = 0
        self.row = 0
        self.col = 0
        self.taken: set[tuple[int, int]] = set()  # by cells that span several rows
        self.cell: list[str] | None = None
        self.exact: str | None = None
        self.last_row = 0

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == "table":
            self.depth += 1
            if self.depth == 1:
                self.row = self.last_row + 1 if self.last_row else 0
        if self.depth != 1:  # outside of tables, or in a table inside a cell
            return
        if tag == "tr":
            self.finish_cell()
            self.row += 1
            self.col = 0
        elif tag in ("td", "th"):
            self.finish_cell()
            self.row = max(self.row, 1)
            self.col += 1
            while (self.row, self.col) in self.taken:
                self.col += 1
            across, down = (self._span(attrs.get(k)) for k in ("colspan", "rowspan"))
            for r in range(self.row, self.row + down):
                for c in range(self.col, self.col + across):
                    self.taken.add((r, c))
            self.cell = []
            self.position = (self.row, self.col)
            self.col += across - 1
            # Excel and LibreOffice add the number that a cell shows rounded.
            self.exact = attrs.get("x:num") or attrs.get("sdval")
            self.last_row = max(self.last_row, self.row)
        elif tag == "br" and self.cell is not None:
            self.cell.append("\n")

    def handle_endtag(self, tag):
        if tag == "table" and self.depth:
            if self.depth == 1:
                self.finish_cell()
            self.depth -= 1
        elif tag in ("td", "th", "tr") and self.depth == 1:
            self.finish_cell()

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(re.sub(r"\s+", " ", data))

    def finish_cell(self):
        if self.cell is None:
            return
        lines = "".join(self.cell).replace("\xa0", " ").split("\n")
        text = "\n".join(line.strip() for line in lines).strip()
        # For a date, the exact value is Excel's internal day count. The text is better.
        exact = self.exact if self.exact and re.fullmatch(r"[^\w]*[\d.,\s]+[^\w]*", text) else None
        self.sheet.put(*self.position, Cell(typed(exact or text)))
        self.cell = None

    @staticmethod
    def _span(value: str | None) -> int:
        return min(max(int(value), 1), 1000) if value and value.isdigit() else 1
