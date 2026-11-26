"""What every file format is turned into."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


class LoadError(Exception):
    """The file can't be read. The message is meant to be shown to the user."""


@dataclass(slots=True)
class Cell:
    value: Any  # what the cell shows; None if the formula's result was never saved
    formula: str | None = None
    number_format: str = "General"


@dataclass
class Sheet:
    name: str
    rows: dict[int, dict[int, Cell]] = field(default_factory=dict)
    source: Any = None  # the openpyxl worksheet it came from, if any, for its formatting

    def get(self, row: int, col: int) -> Cell | None:
        return self.rows.get(row, {}).get(col)

    def put(self, row: int, col: int, cell: Cell) -> None:
        if cell.formula or cell.value not in (None, ""):
            self.rows.setdefault(row, {})[col] = cell

    @property
    def columns(self) -> list[int]:
        return sorted({col for cells in self.rows.values() for col in cells})

    def resultsOnly(self) -> Sheet:
        """The same sheet as if every formula had been typed in as its result."""
        sheet = Sheet(self.name, source=self.source)
        for row, cells in self.rows.items():
            for col, cell in cells.items():
                sheet.put(row, col, Cell(cell.value, None, cell.number_format))

        return sheet


class Workbook(dict[str, Sheet]):
    """Sheets by name, in order."""

    def __init__(self, kind: str, sheets: list[Sheet]):
        super().__init__((sheet.name, sheet) for sheet in sheets)
        self.kind = kind

    @property
    def is_table(self) -> bool:
        """True for files that hold one unnamed table instead of sheets."""
        return self.kind in ("text", "html")

    @property
    def reads_formulas(self) -> bool:
        return self.kind in ("xlsx", "ods", "xml")

    @property
    def has_formulas(self) -> bool:
        return any(c.formula for s in self.values() for cells in s.rows.values() for c in cells.values())
