"""Compare VBA code macro by macro."""

from __future__ import annotations

import re
import textwrap
from collections import Counter
from dataclasses import dataclass
from difflib import SequenceMatcher

from .compare import Change

_START = re.compile(
    r"\s*(?:(?:Public|Private|Friend|Static)\s+)*(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)", re.I
)
_END = re.compile(r"\s*End\s+(?:Sub|Function|Property)\b", re.I)
_PIECES = re.compile(r"""("(?:[^"]|"")*"?|'.*)""")  # quoted text and comments
_EVENT = re.compile(r"(?:workbook|worksheet)_\w+|auto_(?:open|close)", re.I)


@dataclass
class Line:
    number: int
    text: str
    plain: str  # for comparing


@dataclass
class Macro:
    title: str  # such as "Sub UpdatePrices"
    name: str
    lines: list[Line]


def compareMacros(old: dict[str, str], new: dict[str, str]) -> list[Change]:
    """List the changes between two sets of modules (code by module name)."""
    old_lines = {name: _lines(code) for name, code in old.items()}
    new_lines = {name: _lines(code) for name, code in new.items()}
    changes = []

    # A module that is gone while an identical one appeared was renamed.
    for name in [n for n in old_lines if n not in new_lines and not _isBlank(old_lines[n])]:
        code = [line.plain for line in old_lines[name]]
        for other in [n for n in new_lines if n not in old_lines]:
            if code == [line.plain for line in new_lines[other]]:
                changes.append(Change("macro_module_renamed", other, before=name, after=other))
                del old_lines[name], new_lines[other]
                break

    for name in [*new_lines, *(n for n in old_lines if n not in new_lines)]:
        before, after = old_lines.get(name, []), new_lines.get(name, [])
        # Excel makes an empty module for every new sheet. That isn't worth a line.
        if (name not in old_lines or name not in new_lines) and _isBlank(before + after):
            continue

        changes.extend(_compareModule(name, before, after))

    return changes


def _compareModule(module: str, old: list[Line], new: list[Line]) -> list[Change]:
    old_macros, old_rest = _split(old)
    new_macros, new_rest = _split(new)
    pairs = {key: key for key in old_macros if key in new_macros}
    left_new = [key for key in new_macros if key not in pairs]
    for key in [key for key in old_macros if key not in pairs]:
        match = next((n for n in left_new if _similar(old_macros[key], new_macros[n])), None)
        if match:  # renamed
            pairs[key] = match
            left_new.remove(match)

    found = []  # (line, change)
    for change in _changedLines("macro_code_changed", module, "", old_rest, new_rest):
        found.append(change)

    for key, other in pairs.items():
        macro = new_macros[other]
        found += _changedLines(
            "macro_changed", module, macro.title, old_macros[key].lines, macro.lines
        )

    for key, macro in old_macros.items():
        if key not in pairs:
            found.append(_whole("macro_removed", module, macro))

    for key in left_new:
        macro = new_macros[key]
        starts_alone = _EVENT.fullmatch(macro.name)
        found.append(_whole("macro_autorun" if starts_alone else "macro_added", module, macro))

    return [change for _, change in sorted(found, key=lambda item: item[0])]


def _whole(kind: str, module: str, macro: Macro) -> tuple[int, Change]:
    number, code = macro.lines[0].number, _text(macro.lines)
    change = Change(kind, module, f"Line {number}", macro.title)
    if kind == "macro_removed":
        change.before = code
    else:
        change.after = code

    if kind == "macro_autorun":
        change.note = "Excel can start this one without a click, if macros are allowed"

    return number, change


def _changedLines(kind, module, title, old: list[Line], new: list[Line]) -> list[tuple[int, Change]]:
    """One change for each group of neighbouring lines that differ."""
    matcher = SequenceMatcher(None, [x.plain for x in old], [x.plain for x in new], autojunk=False)
    found = []
    for tag, a1, a2, b1, b2 in matcher.get_opcodes():
        if tag == "equal":
            continue

        gone, came = old[a1:a2], new[b1:b2]
        number = (came or gone)[0].number
        change = Change(kind, module, f"Line {number}", title, _text(gone), _text(came))
        found.append((number, change))

    return found


def _split(lines: list[Line]) -> tuple[dict[tuple, Macro], list[Line]]:
    """Separate the macros from the code around them."""
    macros, rest, seen = {}, [], Counter()
    current = None
    for line in lines:
        start = _START.match(line.text) if current is None else None
        if start:
            title = f"{' '.join(start[1].split())} {start[2]}"
            comments = []  # the ones right above a macro belong to it
            while rest and rest[-1].text.lstrip().startswith("'") and (
                rest[-1].number == (comments[0].number if comments else line.number) - 1
            ):
                comments.insert(0, rest.pop())

            current = Macro(title, start[2], comments)
            # The same macro can exist twice, inside #If ... #Else
            seen[title.casefold()] += 1
            macros[title.casefold(), seen[title.casefold()]] = current

        if current is None:
            rest.append(line)
            continue

        current.lines.append(line)
        if _END.match(line.text):
            current = None

    return macros, rest


def _lines(code: str) -> list[Line]:
    return [
        Line(number, text, _plain(text))
        for number, text in enumerate(code.splitlines(), 1)
        if text.strip()
    ]


def _plain(text: str) -> str:
    """Ignore spacing and capital letters, except in quoted text and comments.

    They mean nothing in VBA, and the editor changes the capitals of a name everywhere
    as soon as it is typed differently once.
    """
    pieces = _PIECES.split(text)
    pieces[::2] = [" ".join(piece.split()).casefold() for piece in pieces[::2]]

    return "\0".join(pieces).strip()


def _isBlank(lines: list[Line]) -> bool:
    return all(line.plain.startswith("option ") for line in lines)


def _similar(old: Macro, new: Macro) -> bool:
    a, b = ([line.plain for line in macro.lines[1:-1]] for macro in (old, new))
    return bool(a and b) and SequenceMatcher(None, a, b, autojunk=False).ratio() >= 0.75


def _text(lines: list[Line]) -> str:
    return textwrap.dedent("\n".join(line.text.rstrip() for line in lines))
