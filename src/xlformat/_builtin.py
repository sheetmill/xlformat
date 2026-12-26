"""Excel's built-in number formats: the format string each ``numFmtId`` below 164 stands for.

A cell can name its number format by id alone; Excel writes id 14 for every date typed as a short
date. The strings are what Excel for Mac reports for each id in en-US (CAPTURING.md section 2 item
49), which differ from openpyxl's built-in table at 14 (``m/d/yy``), 44 and 47.
"""

from __future__ import annotations

import re
from collections.abc import Mapping
from enum import IntEnum
from functools import lru_cache
from types import MappingProxyType

from xlformat._platform import Platform, RegionalSettings, check_platform, check_regional
from xlformat._shown import date_separator, own_tags, section_names, shown_by, unspaced

_EXPLICIT: dict[int, str] = {
    0: "General",
    1: "0",
    2: "0.00",
    3: "#,##0",
    4: "#,##0.00",
    5: "$#,##0_);($#,##0)",
    6: "$#,##0_);[Red]($#,##0)",
    7: "$#,##0.00_);($#,##0.00)",
    8: "$#,##0.00_);[Red]($#,##0.00)",
    9: "0%",
    10: "0.00%",
    11: "0.00E+00",
    12: "# ?/?",
    13: "# ??/??",
    14: "m/d/yy",
    15: "d-mmm-yy",
    16: "d-mmm",
    17: "mmm-yy",
    18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM",
    20: "h:mm",
    21: "h:mm:ss",
    22: "m/d/yy h:mm",
    23: "General",
    24: "General",
    25: "General",
    26: "General",
    27: "m/d/yy",
    28: "m/d/yy",
    29: "m/d/yy",
    30: "m/d/yy",
    31: "m/d/yy",
    32: "h:mm:ss",
    33: "h:mm:ss",
    34: "h:mm:ss",
    35: "h:mm:ss",
    36: "m/d/yy",
    37: "#,##0_);(#,##0)",
    38: "#,##0_);[Red](#,##0)",
    39: "#,##0.00_);(#,##0.00)",
    40: "#,##0.00_);[Red](#,##0.00)",
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    42: '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    44: '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
    45: "mm:ss",
    46: "[h]:mm:ss",
    47: "mm:ss.0",
    48: "##0.0E+0",
    49: "@",
    50: "m/d/yy",
    51: "m/d/yy",
    52: "m/d/yy",
    53: "m/d/yy",
    54: "m/d/yy",
    55: "m/d/yy",
    56: "m/d/yy",
    57: "m/d/yy",
    58: "m/d/yy",
    59: "0",
    60: "0.00",
    61: "#,##0",
    62: "#,##0.00",
    63: "$#,##0_);($#,##0)",
    64: "$#,##0_);[Red]($#,##0)",
    65: "$#,##0.00_);($#,##0.00)",
    66: "$#,##0.00_);[Red]($#,##0.00)",
    67: "0%",
    68: "0.00%",
    69: "# ?/?",
    70: "# ??/??",
    71: "m/d/yy",
    72: "m/d/yy",
    73: "d-mmm-yy",
    74: "d-mmm",
    75: "mmm-yy",
    76: "h:mm",
    77: "h:mm:ss",
    78: "m/d/yy h:mm",
    79: "mm:ss",
    80: "[h]:mm:ss",
    81: "mm:ss.0",
}
CUSTOM_FORMAT_START = 164
"""The first id a file defines itself (``<numFmt>``); ids below it are built in."""

BUILTIN_FORMATS: Mapping[int, str] = MappingProxyType(
    {i: _EXPLICIT.get(i, "General") for i in range(CUSTOM_FORMAT_START)}
)
"""Every built-in id, 0 to 163, and the format string Excel for Mac uses for it in en-US.

Keyed by plain ``int``; a :class:`BuiltinFormat` member looks up its id (``BUILTIN_FORMATS[
BuiltinFormat.SHORT_DATE]``), since it equals and hashes as the id."""


class BuiltinFormat(IntEnum):
    """Names for the built-in number format ids Excel defines in every language.

    The ids 0 to 22 and 37 to 49 (ECMA-376 Part 1 section 18.8.30, which gives their codes but no
    names). A member is its id, an ``int``: it passes wherever an id is taken (``builtin_format``,
    a file's ``numFmtId``, an editing package's ``number_format=``) and writes as the id, so a
    file names the format by id without a ``<numFmt>`` record, as Excel writes it. Names follow
    Excel's Format Cells categories and ribbon commands where one exists (``SHORT_DATE``,
    ``ACCOUNTING``, ``TEXT``) and otherwise describe the code; Microsoft names none of these ids
    (its implementation notes, [MS-OI29500] section 2.1.712, give codes only). The ids 23 to 36
    and 50 to 81, which the standard reserves for East Asian locales, have no member; pass the
    ``int``.

    What follows the viewer's regional settings (captured under each on both platforms, CAPTURING.md
    section 2 items 49, 70, 168, 169 and 174): ``SHORT_DATE`` (14) and ``SHORT_DATE_TIME`` (22) show
    the short date, ``m/d/yy`` on the Mac and ``m/d/yyyy`` on Windows in en-US; ``DATE_D_MMM_YY``
    (15), ``DATE_D_MMM`` (16) and ``DATE_MMM_YY`` (17) its separator and padded day; ``TIME_H_MM``
    (20), ``TIME_H_MM_SS`` (21) and 22 the system time's padded hour; the ids 18 and 19 the hour of
    a 12-hour time that pads it, and the half days; and the currency, accounting and parentheses
    members (5 to 8 and 37 to 44) the currency and its layout. :func:`builtin_format` gives each
    one's code. In en-US every other member's code is the same on both platforms.
    """

    #: ``General``
    GENERAL = 0
    #: ``0``
    INTEGER = 1
    #: ``0.00``
    DECIMAL_2 = 2
    #: ``#,##0``
    THOUSANDS = 3
    #: ``#,##0.00``
    THOUSANDS_DECIMAL_2 = 4
    #: ``$#,##0_);($#,##0)``
    CURRENCY = 5
    #: ``$#,##0_);[Red]($#,##0)``
    CURRENCY_RED = 6
    #: ``$#,##0.00_);($#,##0.00)``
    CURRENCY_DECIMAL_2 = 7
    #: ``$#,##0.00_);[Red]($#,##0.00)``
    CURRENCY_DECIMAL_2_RED = 8
    #: ``0%``
    PERCENT = 9
    #: ``0.00%``
    PERCENT_DECIMAL_2 = 10
    #: ``0.00E+00``
    SCIENTIFIC = 11
    #: ``# ?/?``
    FRACTION_1_DIGIT = 12
    #: ``# ??/??``
    FRACTION_2_DIGITS = 13
    #: ``m/d/yy`` on the Mac, ``m/d/yyyy`` on Windows: the viewer's short date
    SHORT_DATE = 14
    #: ``d-mmm-yy``
    DATE_D_MMM_YY = 15
    #: ``d-mmm``
    DATE_D_MMM = 16
    #: ``mmm-yy``
    DATE_MMM_YY = 17
    #: ``h:mm AM/PM``
    TIME_H_MM_AM_PM = 18
    #: ``h:mm:ss AM/PM``
    TIME_H_MM_SS_AM_PM = 19
    #: ``h:mm``
    TIME_H_MM = 20
    #: ``h:mm:ss``
    TIME_H_MM_SS = 21
    #: the short date, then ``h:mm``
    SHORT_DATE_TIME = 22
    #: ``#,##0_);(#,##0)``
    THOUSANDS_PARENS = 37
    #: ``#,##0_);[Red](#,##0)``
    THOUSANDS_PARENS_RED = 38
    #: ``#,##0.00_);(#,##0.00)``
    THOUSANDS_DECIMAL_2_PARENS = 39
    #: ``#,##0.00_);[Red](#,##0.00)``
    THOUSANDS_DECIMAL_2_PARENS_RED = 40
    #: ``_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)``
    ACCOUNTING_NO_SYMBOL = 41
    #: ``_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)``
    ACCOUNTING = 42
    #: the ribbon's Comma Style
    ACCOUNTING_NO_SYMBOL_DECIMAL_2 = 43
    #: the ribbon's Accounting Number Format
    ACCOUNTING_DECIMAL_2 = 44
    #: ``mm:ss``
    TIME_MM_SS = 45
    #: ``[h]:mm:ss``
    ELAPSED_H_MM_SS = 46
    #: ``mm:ss.0``
    TIME_MM_SS_0 = 47
    #: ``##0.0E+0``
    ENGINEERING = 48
    #: ``@``
    TEXT = 49


# the ids whose string follows the viewer's settings, by what they hold (CAPTURING.md section 2
# items 70 and 168): the system short date, alone or before " h:mm"; a named month; an hour the
# system time may pad; a currency layout, with the symbol or without
_SHORT_DATE_IDS = frozenset(i for i, f in _EXPLICIT.items() if f in ("m/d/yy", "m/d/yy h:mm"))
_MONTH_IDS = frozenset(i for i, f in _EXPLICIT.items() if f in ("d-mmm-yy", "d-mmm", "mmm-yy"))
_HOUR_IDS = frozenset(i for i, f in _EXPLICIT.items() if f in ("h:mm", "h:mm:ss", "m/d/yy h:mm"))
_HALF_DAY_IDS = frozenset(i for i, f in _EXPLICIT.items() if "AM/PM" in f)
_LAYOUT_IDS = frozenset(i for i, f in _EXPLICIT.items() if "(" in f)
_PLAIN_SYMBOL = re.compile(r"[$€£¥+\-]+")


def _month_code(code: str, settings: RegionalSettings, platform: str) -> str:
    """The ids 15 to 17: the short date's separator and padded day, as the country joins them."""
    assert settings.short_date is not None
    separator = date_separator(settings.short_date)
    day = "dd" if re.search("dd", settings.short_date, re.IGNORECASE) else "d"
    from xlformat._countries import country_row  # large, and few formats need it

    row = country_row(platform, settings.region)
    if separator == "/":
        separator = row.slash
    elif row.spaced:  # dd. mmm yy
        return code.replace("-", " ").replace("d ", f"{day}{separator} ")
    return code.replace("d-", day + "-").replace("-", separator)


def _layout_code(code: str, settings: RegionalSettings) -> str:
    """The ids 5 to 8 and 37 to 44: numbers laid out as the region writes money.

    The positive pattern places the symbol; of the negative one only its sign counts: parentheses, a
    minus before everything, after everything, or between the symbol and the number. An id without a
    symbol keeps the side it would stand on.
    """
    positive, negative = settings.currency_pattern, settings.negative_currency_pattern
    assert positive is not None
    assert negative is not None
    symbol = settings.currency or ""
    if symbol and not _PLAIN_SYMBOL.fullmatch(symbol):
        symbol = f'"{symbol}"'
    if "$" not in code:
        symbol = gap = ""
    else:
        gap = " " if " " in positive else ""
    leads = positive[0] == "$"
    before, after = (symbol + gap, "") if leads else ("", gap + symbol)
    n = "#,##0.00" if "0.00" in code else "#,##0"
    if "*" in code:
        return _accounting_code(n, before, after, negative, leads=leads)
    red = "[Red]" if "[Red]" in code else ""
    amount = before + n + after
    if "(" in negative:
        return f"{amount}_);{red}({amount})"
    if negative[0] == "-":
        return f"{amount};{red}-{amount}"
    if negative[-1] == "-":
        return f"{amount}_-;{red}{amount}-"
    if leads:
        return f"{amount};{red}{before}-{n}"
    return f"{n}_-{after};{red}{n}-{after}"


def _accounting_code(n: str, before: str, after: str, negative: str, *, leads: bool) -> str:
    """The ids 41 to 44: the symbol at the cell's edge, a dash for zero, pads for the sign."""
    dash = '"-"??' if "." in n else '"-"'
    if "(" in negative:
        if leads:
            return f"_({before}* {n}_);_({before}* ({n});_({before}* {dash}_);_(@_)"
        return f"_ * {n}_){after}_ ;_ * ({n}){after}_ ;_ * {dash}_){after}_ ;_ @_ "
    if negative[0] == "-":
        rest = f"_-{before}* {dash}{after}_-;_-@_-"
        return f"_-{before}* {n}{after}_-;-{before}* {n}{after}_-;{rest}"
    if negative[-1] == "-":
        rest = f"_-{before}* {dash}{after}_-;_-@_-"
        return f"_-{before}* {n}{after}_-;_-{before}* {n}{after}-;{rest}"
    if leads:
        return f"_ {before}* {n}_ ;_ {before}* -{n}_ ;_ {before}* {dash}_ ;_ @_ "
    return f"_ * {n}_-{after}_ ;_ * {n}-{after}_ ;_ * {dash}_-{after}_ ;_ @_ "


@lru_cache(maxsize=512)
def _regional_code(number_format_id: int, settings: RegionalSettings, platform: str) -> str:
    code = _EXPLICIT[number_format_id]
    if number_format_id in _SHORT_DATE_IDS:
        assert settings.short_date is not None
        code = unspaced(settings.short_date) + code.removeprefix("m/d/yy")
    if number_format_id in _HOUR_IDS and re.search("hh", settings.time or "", re.IGNORECASE):
        return code.replace("h:mm", "hh:mm")
    time = settings.time or ""
    if number_format_id in _HALF_DAY_IDS and "hh" in time and "AM/PM" in time:
        code = code.replace("h:mm", "hh:mm")
    if number_format_id in _HALF_DAY_IDS and settings.am_pm != ("AM", "PM"):
        # without a tag it is English; [$-400] is the viewer's language, for a region whose own tag
        # shows other half days or none
        own = own_tags(settings.region)[0]
        shown = section_names(own, shown_by(settings), platform == "mac").am_pm
        return f"[$-{own if shown == settings.am_pm else 400}]{code}"
    if number_format_id in _MONTH_IDS:
        return _month_code(code, settings, platform)
    if number_format_id in _LAYOUT_IDS:
        return _layout_code(code, settings)
    return code


_REGIONAL_IDS = _SHORT_DATE_IDS | _MONTH_IDS | _HOUR_IDS | _HALF_DAY_IDS | _LAYOUT_IDS


def builtin_format(
    number_format_id: int,
    *,
    platform: str | Platform | None = None,
    regional_settings: RegionalSettings | None = None,
) -> str:
    """The format string Excel uses for the built-in ``numFmtId`` ``number_format_id``.

    For a cell that names its format by id alone. Where the file gives the format a code (a
    ``<numFmt>`` record), pass that code to the format functions instead: Excel keeps its currency
    and layout whatever the viewer's region, and only the separators and names are the viewer's.

    The string is the region's own form of the format, in the English letters and separators a file
    stores. In en-US the table is the same on both platforms but for the short date (CAPTURING.md
    section 2 items 49 and 70). ``regional_settings`` changes (item 168):

    - the short date's ids (14, 27 to 31, 36, 50 to 58, 71 and 72, and before `` h:mm`` 22 and 78):
      the settings' ``short_date``, by default ``m/d/yy`` on the Mac and ``m/d/yyyy`` on Windows;
    - the ids with a month's name (15 to 17 and 73 to 75): the short date's separator, a slash as
      ``-``, or as ``/`` in some regions, and its padded day; German sets the name between spaces
      (``dd. mmm yy``);
    - the clock's ids (20 to 22, 32 to 35 and 76 to 78): ``hh`` where ``time`` pads the hour;
    - the ids 18 and 19: ``hh`` where a 12-hour ``time`` pads the hour, and a language tag before
      the code where the half days are not ``AM`` and ``PM`` (``[$-80a]hh:mm AM/PM``), since a
      code without one shows these;
    - the currency and accounting ids (5 to 8, 41 to 44 and 63 to 66), and the ids 37 to 40, which
      have no symbol: ``currency``, ``currency_pattern`` and ``negative_currency_pattern``.

    ``number_format_id`` may be a :class:`~xlformat.BuiltinFormat` member: ``builtin_format(
    BuiltinFormat.SHORT_DATE, platform="windows")`` is ``"m/d/yyyy"``.

    Raises:
        ValueError: ``number_format_id`` is negative or a custom id (164 or more), whose string the
            file itself holds.
    """
    p = check_platform(platform, "builtin_format", windows=True)
    regional = check_regional(regional_settings, p)
    if not 0 <= number_format_id < CUSTOM_FORMAT_START:
        msg = (
            f"{number_format_id!r} is not a built-in number format id (0 to "
            f"{CUSTOM_FORMAT_START - 1}); custom ids are defined in the file"
        )
        raise ValueError(msg)
    if number_format_id in _REGIONAL_IDS:
        return _regional_code(number_format_id, regional, p.name)
    return BUILTIN_FORMATS[number_format_id]
