"""Compare two files from start to finish. The command and the Excel add-in both use this."""

from __future__ import annotations

import gc
import os
import subprocess
import sys
import tempfile
from dataclasses import dataclass, field
from pathlib import Path

from .align import closestSheet, findHeader, headerText
from .compare import Change, Comparison, compareInDetail
from .loader import loadWorkbook
from .macros import compareMacros
from .sidebyside import writeSideBySide
from .model import LoadError, Workbook
from .vba import CODE_SUFFIXES, loadCodeFile, loadMacros


@dataclass
class Result:
    old: Path
    new: Path
    comparison: Comparison
    notes: list[str] = field(default_factory=list)  # what the files didn't allow

    @property
    def changes(self) -> list[Change]:
        return self.comparison.changes

    def save(self, path: Path) -> None:
        """Save both versions side by side in a workbook."""
        if path.suffix.lower() != ".xlsx":
            raise LoadError("The report name must end in .xlsx")

        if path.resolve() in (self.old.resolve(), self.new.resolve()):
            raise LoadError("The report can't overwrite one of the files being compared.")

        try:
            writeSideBySide(self.comparison, path, self.old.name, self.new.name, self.notes)
        except PermissionError as error:
            hint = (
                "If it is open in Excel, close it and try again."
                if os.name == "nt"
                else "You may not write to that folder. In Docker, add this after --rm: "
                '--user "$(id -u):$(id -g)"'
            )
            raise LoadError(f"Can't write {path}. {hint}") from error
        except OSError as error:
            raise LoadError(f"Can't write {path}: {error.strerror}") from error

    def saveNextToNew(self) -> Path:
        """Save it beside the later version, or with the temporary files if that isn't allowed."""
        for folder in (self.new.resolve().parent, Path(tempfile.gettempdir())):
            path = folder / f"{self.new.stem} - compared.xlsx"
            number = 2
            while path.exists():  # never overwrite: someone may have added remarks to it
                path = folder / f"{self.new.stem} - compared ({number}).xlsx"
                number += 1

            try:
                self.save(path)
                return path
            except LoadError as error:
                problem = error

        raise problem


def compareFiles(old_path: Path, new_path: Path, key: str | None = None) -> Result:
    # Python's search for unused memory takes a third of the time with large files and finds nothing.
    was_on = gc.isenabled()
    gc.disable()
    try:
        return _compareFiles(old_path, new_path, key)
    finally:
        if was_on:
            gc.enable()


def _compareFiles(old_path: Path, new_path: Path, key: str | None) -> Result:
    are_code = [path.suffix.lower() in CODE_SUFFIXES for path in (old_path, new_path)]
    if all(are_code):
        name = new_path.name
        changes = compareMacros({name: loadCodeFile(old_path)}, {name: loadCodeFile(new_path)})
        return Result(old_path, new_path, Comparison(changes, []))

    if any(are_code):
        raise LoadError("Compare two Excel files or two macro files, not one of each.")

    if old_path.suffix.lower() == new_path.suffix.lower() == ".xlam":
        changes = compareMacros(loadMacros(old_path), loadMacros(new_path))
        return Result(old_path, new_path, Comparison(changes, []), ["For add-ins, only the macros are compared."])

    old, new = loadWorkbook(old_path), loadWorkbook(new_path)
    if key and not _hasColumn(key, old, new):
        raise LoadError(f'No sheet has a column called "{key}".')

    notes = _limits((old_path.name, old), (new_path.name, new))
    comparison = compareInDetail(old, new, key)
    comparison.changes += compareMacros(loadMacros(old_path), loadMacros(new_path))

    return Result(old_path, new_path, comparison, notes)


def openFile(path: Path) -> None:
    """Open a file in the program that belongs to it, normally Excel."""
    if os.name == "nt":
        os.startfile(path)
    else:
        subprocess.Popen(
            ["open" if sys.platform == "darwin" else "xdg-open", str(path)],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )


def _limits(*files: tuple[str, Workbook]) -> list[str]:
    """What the file formats don't allow, so that silence isn't mistaken for "no change"."""
    notes = []
    for name, book in files:
        if book.kind in ("xls", "xlsb"):
            notes.append(f"The formulas in {name} can't be read, so only results are compared.")
        elif book.is_table and any(other.has_formulas for _, other in files):
            notes.append(f"{name} has no formulas, so only results are compared.")

    for (_, table), (_, book) in (files, files[::-1]):
        if table.is_table and len(book) > 1:
            sheet = closestSheet(next(iter(table.values())), book)
            notes.append(f'Only the most similar sheet, "{sheet}", is compared.')

    return notes


def _hasColumn(key: str, *books) -> bool:
    wanted = " ".join(key.split()).casefold()
    return any(
        headerText(sheet, findHeader(sheet), col).casefold() == wanted
        for book in books
        for sheet in book.values()
        for col in sheet.columns
    )
