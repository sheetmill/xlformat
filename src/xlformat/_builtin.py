"""Excel's built-in number formats: the format string each ``numFmtId`` below 164 stands for.

A cell can name its number format by id alone; Excel writes id 14 for every date typed as a short
date. The strings are what Excel for Mac reports for each id in en-US (CAPTURING.md section 2 item
49), which differ from openpyxl's built-in table at 14 (``m/d/yy``), 44 and 47.
"""

from __future__ import annotations

from collections.abc import Mapping
from enum import IntEnum
from types import MappingProxyType

from xlformat._platform import Platform, RegionalSettings, check_platform, check_regional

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

    What follows the viewer's system: ``SHORT_DATE`` (14) and ``SHORT_DATE_TIME`` (22) show the
    viewer's short date, ``m/d/yy`` on the Mac and ``m/d/yyyy`` on Windows in en-US. On the Mac a
    custom short date set in macOS changes them, and ``DATE_D_MMM_YY`` (15) and ``DATE_D_MMM``
    (16) pad the day to match (captured, CAPTURING.md section 2 items 49 and 70). For Windows it
    rests on Microsoft's `Format numbers as dates or times
    <https://support.microsoft.com/en-us/excel/format-numbers-as-dates-or-times>`__: date formats
    marked with an asterisk in Format Cells follow the regional settings in Control Panel; the page
    names no ids, and no capture here sets them. Every other member's code is the same on both
    platforms in en-US, captured at each platform's default only.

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


# the ids whose en-US string is the system short date, alone or before " h:mm": on Windows every
# one of them is m/d/yyyy where the Mac shows m/d/yy (CAPTURING.md section 2 item 70)
_SHORT_DATE_IDS = frozenset(i for i, f in _EXPLICIT.items() if f in ("m/d/yy", "m/d/yy h:mm"))


def builtin_format(
    number_format_id: int,
    *,
    platform: str | Platform | None = None,
    regional_settings: RegionalSettings | None = None,
) -> str:
    """The format string Excel uses for the built-in ``numFmtId`` ``number_format_id``.

    The table is Excel's in en-US, the Mac's and Windows' the same apart from the short-date ids
    below (CAPTURING.md section 2 items 49 and 70). What a cell shows under
    some ids depends on the viewer's system: Excel for Mac follows a custom short-date format set in
    macOS for ids 14 and 22, and pads the day of 15 and 16 to match, while the region alone changes
    nothing on the Mac. For Excel on Windows, Microsoft's "Format numbers as dates or times"
    says that "Date and time formats that begin with an asterisk (*) respond to changes in
    regional date and time settings that are specified in Control Panel"
    (https://support.microsoft.com/en-us/excel/format-numbers-as-dates-or-times).
    ``regional_settings`` chooses the short date (``short_date``; the default is the platform's
    en-US preset, ``m/d/yy`` on the Mac and ``m/d/yyyy`` on Windows) of the ids whose en-US
    string is the short date: 14, 27 to 31, 36, 50 to 58, 71 and 72, and before `` h:mm`` 22
    and 78 (CAPTURING.md section 2 item 70); every other id is the en-US table's string, the
    same on both platforms. Ids 14 and 22 follow a custom short date on the Mac; the others are
    captured at each platform's en-US default only.

    ``number_format_id`` may be a :class:`~xlformat.BuiltinFormat` member: ``builtin_format(
    BuiltinFormat.SHORT_DATE, platform="windows")`` is ``"m/d/yyyy"``.

    Raises:
        ValueError: ``number_format_id`` is negative or a custom id (164 or more), whose string the
            file itself holds.
    """
    regional = check_regional(
        regional_settings, check_platform(platform, "builtin_format", windows=True)
    )
    if not 0 <= number_format_id < CUSTOM_FORMAT_START:
        msg = (
            f"{number_format_id!r} is not a built-in number format id (0 to "
            f"{CUSTOM_FORMAT_START - 1}); custom ids are defined in the file"
        )
        raise ValueError(msg)
    if number_format_id in _SHORT_DATE_IDS:
        time = BUILTIN_FORMATS[number_format_id].removeprefix("m/d/yy")
        return f"{regional.short_date}{time}"
    return BUILTIN_FORMATS[number_format_id]
