"""Compare a workbook's cell with a CSV value that was written the way the cell looks.

Excel exports 58000 as "58,000" and 0.125 as "13%" if the cell shows them like that.
"""

from __future__ import annotations

import math
import re
from datetime import date, datetime
from typing import Any

from .model import Cell

_SHOWN_NUMBER = re.compile(r"[^\w.,()-]*(\(?-?)[^\w.,()-]*([\d., \u00a0\u202f']*\d)([^\w.,()-]*%?[^\w.,()-]*)\)?-?")
_SHOWN_DATE = re.compile(r"(\d{1,4})[/.-](\d{1,2})[/.-](\d{1,4})(?: 0?0:00(?::00)?)?")


def looksTheSame(cell: Cell, shown: Any) -> bool:
    """True if `shown` is what the cell displays. Call it only for values that differ."""
    value = cell.value
    if isinstance(value, bool):
        return False

    if isinstance(value, (int, float)):
        if isinstance(shown, bool) or not isinstance(shown, (int, float, str)):
            return False

        return _sameNumber(value, cell.number_format, str(shown))

    if isinstance(value, date) and isinstance(shown, str):
        return _sameDate(value, shown.strip())

    return isinstance(value, str) and isinstance(shown, str) and value.strip() == shown.strip()


def _sameNumber(value: float, number_format: str, shown: str) -> bool:
    match = _SHOWN_NUMBER.fullmatch(shown.strip())
    if not match:
        return False

    percent = "%" in match[3]
    if percent:
        value *= 100

    if ("-" in shown or "(" in shown) != (value < 0) and round(value, 6):
        return False

    digits = re.sub(r"[ \u00a0\u202f']", "", match[2])
    for whole, fraction in _readings(digits):
        if number_format in ("", "General"):
            # Shows all the digits it has room for, and never adds zeros at the end.
            if number_format and (fraction.endswith("0") or not whole.isdigit()):
                continue

            places = len(fraction) if len(fraction) >= 5 else 12
        else:
            decimals = re.search(r"\.([0#?]+)", number_format.split(";")[0])
            places = len(decimals[1]) if decimals else 0
            if len(fraction) > places:
                continue

        number = float(f"{re.sub('[.,]', '', whole)}.{fraction or 0}")
        if math.isclose(abs(value), number, rel_tol=1e-12, abs_tol=0.5000001 * 10**-places):
            return True

    return False


def _readings(digits: str) -> list[tuple[str, str]]:
    """Ways to split into a whole part and decimals: 1,234.5 and 1.234,5 are both used."""
    last = max(digits.rfind(","), digits.rfind("."))
    if last < 0:
        return [(digits, "")]

    whole, separator, after = digits[:last], digits[last], digits[last + 1 :]
    grouped = re.fullmatch(r"\d{1,3}(?:[.,]\d{3})+", digits) and len(set(re.sub(r"\d", "", digits))) == 1
    if grouped:
        # 1,234 is a thousand in some countries. As a decimal it needs a format with 3 places.
        return [(digits, "")] + ([(whole, after)] if digits.count(separator) == 1 and whole == "0" else [])

    return [] if separator in whole else [(whole, after)]


def _sameDate(value: date, shown: str) -> bool:
    match = _SHOWN_DATE.fullmatch(shown)
    if not match or (isinstance(value, datetime) and value.time() != datetime.min.time()):
        return False

    a, b, c = map(int, match.groups())
    day, month, year = value.day, value.month, value.year
    years = (year, year % 100)

    return (a in years and (b, c) == (month, day)) or (c in years and (a, b) in ((month, day), (day, month)))
