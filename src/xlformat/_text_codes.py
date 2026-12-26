"""How ``TEXT`` reads a format code: by the viewer's letters and separators.

A file stores every number format in English, and so does this package. ``TEXT``'s second argument
is a text the function reads as the Format Cells dialog would: in German ``TT.MM.JJJJ`` is
``dd.mm.yyyy``, ``0,00`` is ``0.00`` and ``Standard`` is ``General``, while ``yyyy`` is the letters
``yyyy``. ``english_code`` writes such a text as the English code (CAPTURING.md section 2 items
168 and 174).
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
_TEXTS = r'"[^"]*"?|\\.|_.|\*.|\[(?P<bracket>[^\]]*)\]'
_BRACKETS = re.compile(_TEXTS, re.DOTALL)
_ENGLISH_HALF_DAYS = ("AM", "PM")
_SPACES = " \xa0\u202f"  # Excel for Mac reads any of them for another


@lru_cache(maxsize=32)
def _kept(am_pm: tuple[str, ...], mac: bool) -> re.Pattern[str]:
    """What a section keeps as it stands: texts, brackets, exponents and the half days' marker.

    The marker is ``AM/PM`` everywhere, and the viewer's own half days in either case. ``A/P`` is
    one only where these are ``AM`` and ``PM``.
    """
    own = "/".join(am_pm)
    spaced = "".join(f"[{_SPACES}]" if mac and c in _SPACES else re.escape(c) for c in own)
    short = "|a/p" if tuple(am_pm) == _ENGLISH_HALF_DAYS else ""
    return re.compile(rf"{_TEXTS}|(?P<marker>am/pm|{spaced}{short})|e[+-]", re.I | re.DOTALL)


def _bound(inner: str, point: str) -> str:
    """A condition in English: its bound is the number it starts with, whatever stands after."""
    found = re.match(rf"([<>=]+\s*)([+-]?)(\d*)(?:{re.escape(point)}(\d+))?", inner)
    if found is None or not (inner[found.end() :] or found[3] or found[4]):
        return inner  # no bound at all, which the parser refuses
    sign, whole, decimals = found[2], found[3] or "0", found[4]
    rest = inner[found.end() :]
    if not (found[3] or found[4]) and rest[0] not in ".,":
        return inner
    return f"{found[1]}{sign}{whole}" + (f".{decimals}" if decimals else "")


@lru_cache(maxsize=1024)
def _bounded(code: str) -> str:
    """An English code whose conditions' bounds are read as ``TEXT`` reads them."""

    def one(found: re.Match[str]) -> str:
        inner = found["bracket"]
        return f"[{_bound(inner, '.')}]" if inner and inner[0] in "<>=" else found[0]

    return _BRACKETS.sub(one, code)


def english_code(code: str, settings: RegionalSettings, *, mac: bool) -> str:
    """The English format code a text means to ``TEXT`` under resolved settings."""
    return ";".join(_section(part, settings, mac) for part in split_sections(code))


def _section(code: str, settings: RegionalSettings, mac: bool) -> str:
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
    assert settings.am_pm is not None
    keeps = _kept(settings.am_pm, mac)
    codes = _codes(letters)
    named = re.compile(re.escape(general), re.IGNORECASE)
    dated = _is_dated(code, codes, named, keeps)
    slash = dated and date_separator(settings.short_date) != "/"  # a character
    marks = [(point, "."), (comma, "\\" + comma if dated else ",")]
    if comma == " " and not (mac or dated):
        marks.append(("\u202f", ","))  # but a no-break space (U+00A0) is a character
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
        if kept := keeps.match(code, i):
            inner = kept["bracket"]
            if inner and inner[0].isalpha() and len({*inner.lower()}) == 1:
                out.append(f"[{''.join(_elapsed(codes, c) for c in inner)}]")
                coded = True
            elif inner and inner[0] in "<>=":
                out.append(f"[{_bound(inner, point)}]")
            elif kept["marker"]:
                short = kept[0].lower() == "a/p"
                out.append(kept[0] if short or kept[0].lower() == "am/pm" else "AM/PM")
                coded = True
            else:
                out.append(kept[0])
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
        if code[i : i + 3].lower() == "a/p" and not {c, code[i + 2]} & codes.keys():
            if not dated:
                msg = f"A/P is no half day beside {'/'.join(settings.am_pm)}: {code!r}"
                raise FormatError(msg)
            out.append(f"{c}\\/{code[i + 2]}")  # letters, which are no marker here
            i += 3
            continue
        if c in codes:
            out.append(codes[c])
            coded = True
        elif c in ".," or (slash and coded and c == "/") or c.lower() in _ENGLISH_CODES:
            out.append("\\" + c)
        else:
            out.append(c)
        i += 1
    return "".join(out)


def _is_dated(
    code: str, codes: dict[str, str], named: re.Pattern[str], keeps: re.Pattern[str]
) -> bool:
    """Whether a section holds a date or time code."""
    rest = named.sub("", code)
    for kept in keeps.finditer(code):
        inner = (kept["bracket"] or "").lower()
        if kept["marker"] or (inner and inner[0].isalpha() and len({*inner}) == 1):
            return True
    return any(c in codes for c in keeps.sub("", rest))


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
def _read(code: str, settings: RegionalSettings, mac: bool) -> NumberFormat:
    return NumberFormat.parse(english_code(code, settings, mac=mac))


def read_code(code: str, settings: RegionalSettings, *, mac: bool) -> NumberFormat:
    """The format ``TEXT`` reads ``code`` as; ``FormatError`` where it is refused."""
    if settings is _EN_US_WINDOWS or settings is _EN_US_MAC:
        return NumberFormat.parse(_bounded(code) if "[" in code else code)
    return _read(code, settings, mac)
