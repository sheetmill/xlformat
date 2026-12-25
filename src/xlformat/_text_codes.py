"""How ``TEXT`` reads a format code: by the viewer's letters and separators.

A file stores every number format in English, and so does this package. ``TEXT``'s second argument
is a text the function reads as the Format Cells dialog would: in German ``TT.MM.JJJJ`` is
``dd.mm.yyyy``, ``0,00`` is ``0.00`` and ``Standard`` is ``General``, while ``yyyy`` is the letters
``yyyy``. ``english_code`` writes such a text as the English code (CAPTURING.md section 2
item 168).
"""

from __future__ import annotations

import re
from functools import lru_cache

from xlformat._errors import FormatError
from xlformat._parser import SURE_MINUTE, NumberFormat, split_sections
from xlformat._platform import _EN_US_MAC, _EN_US_WINDOWS, RegionalSettings
from xlformat._regions import FormatLetters
from xlformat._shown import date_separator

_ENGLISH = {
    "year": "y",
    "month": "m",
    "day": "d",
    "hour": "h",
    "minute": "m",
    "second": "s",
}
# English codes that are no code of a region that writes them with another letter
_ENGLISH_CODES = frozenset("ymdhs")
_KEPT = re.compile(
    r'"[^"]*"?|\\.|_.|\*.|\[(?P<bracket>[^\]]*)\]|am/pm|a/p|e[+-]', re.IGNORECASE | re.DOTALL
)


def english_code(code: str, settings: RegionalSettings) -> str:
    """The English format code a text means to ``TEXT`` under resolved settings."""
    return ";".join(_section(part, settings) for part in split_sections(code))


def _section(code: str, settings: RegionalSettings) -> str:
    """One section in English.

    In a section with a date or time code the thousands separator is a character. After the first
    code so is a slash, where the short date has another separator, and the decimal separator, but
    before a second's zeros.
    """
    letters, general = settings.format_letters, settings.general_name
    point, comma = settings.decimal_separator, settings.thousands_separator
    assert letters is not None
    assert general is not None
    assert point is not None
    assert comma is not None
    assert settings.short_date is not None
    codes = _codes(letters)
    named = re.compile(re.escape(general), re.IGNORECASE)
    dated = _is_dated(code, codes, named)
    slash = dated and date_separator(settings.short_date) != "/"  # a character
    marks = [(point, "."), (comma, "\\" + comma if dated else ",")]
    out: list[str] = []
    coded = False  # a date or time code stands before
    i = 0
    while i < len(code):
        if dated and coded and code.startswith(point, i) and code[i + len(point) :][:1] != "0":
            out.append(f'"{point}"')
            i += len(point)
            continue
        mark = next(((m, text) for m, text in marks if m and code.startswith(m, i)), None)
        if mark is not None:
            out.append(mark[1])
            i += len(mark[0])
            continue
        if kept := _KEPT.match(code, i):
            inner = kept["bracket"]
            if inner and inner[0].isalpha() and len({*inner.lower()}) == 1:
                out.append(f"[{''.join(_elapsed(codes, c) for c in inner)}]")
                coded = True
            elif inner and inner[0] in "<>=":
                # the bound ends at a point that is not the viewer's
                bound = inner if point == "." else inner.partition(".")[0].replace(point, ".")
                out.append(f"[{bound}]")
            else:
                out.append(kept[0])
                coded = coded or kept[0].lower() in ("am/pm", "a/p")
            i = kept.end()
            continue
        if general.lower() != "general" and code[i : i + 7].lower() == "general":
            msg = f"General is {general!r} here: {code!r}"
            raise FormatError(msg)
        if found := named.match(code, i):
            out.append("General")
            i = found.end()
            continue
        c = code[i]
        if c in codes:
            out.append(codes[c])
            coded = True
        elif c in ".," or (slash and coded and c == "/") or c.lower() in _ENGLISH_CODES:
            out.append("\\" + c)
        else:
            out.append(c)
        i += 1
    return "".join(out)


def _is_dated(code: str, codes: dict[str, str], named: re.Pattern[str]) -> bool:
    """Whether a section holds a date or time code."""
    rest = named.sub("", code)
    for kept in _KEPT.finditer(code):
        text = kept[0].lower()
        inner = (kept["bracket"] or "").lower()
        if text in ("am/pm", "a/p") or (inner and inner[0].isalpha() and len({*inner}) == 1):
            return True
    return any(c in codes for c in _KEPT.sub("", rest))


def _elapsed(codes: dict[str, str], letter: str) -> str:
    """A letter in brackets: an elapsed count of hours, minutes or seconds."""
    return {SURE_MINUTE: "m"}.get(codes.get(letter, letter), codes.get(letter, letter))


@lru_cache(maxsize=32)
def _codes(letters: FormatLetters) -> dict[str, str]:
    """The English letter each letter stands for, in both cases unless two codes share them."""
    given = {name: getattr(letters, name) for name in _ENGLISH}
    english = dict(_ENGLISH)
    if letters.month != letters.minute:  # the minute's own letter is one whatever stands beside it
        english["minute"] = SURE_MINUTE
    codes: dict[str, str] = {}
    for name, letter in given.items():
        shared = any(o != letter and o.lower() == letter.lower() for o in given.values())
        for c in (letter,) if shared else (letter.lower(), letter.upper()):
            codes[c] = english[name]
    return codes


@lru_cache(maxsize=1024)
def _read(code: str, settings: RegionalSettings) -> NumberFormat:
    return NumberFormat.parse(english_code(code, settings))


def read_code(code: str, settings: RegionalSettings) -> NumberFormat:
    """The format ``TEXT`` reads ``code`` as; ``FormatError`` where it is refused."""
    if settings is _EN_US_WINDOWS or settings is _EN_US_MAC:
        return NumberFormat.parse(code)
    return _read(code, settings)
