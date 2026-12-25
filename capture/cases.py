"""Capture suites: which (value, format, width, date system) combinations Excel is asked about.

Each suite is a function returning ``Case`` objects. A case names the fact it exercises in
``tag`` so a failure reads as "rounding tie" rather than a row number. Suites are small cross
products chosen for one purpose each.
"""

from __future__ import annotations

import math
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from decimal import Decimal
from fractions import Fraction
from functools import partial
from pathlib import Path
from string import ascii_uppercase
from typing import Literal, cast

from capture.schema import read_rows

ROOT = Path(__file__).resolve().parents[1]

# Excel column widths (dialog units) used by width suites. 255 is Excel's maximum and stands
# in for "wide enough for anything" when string value is read instead of the clipboard.
GENERAL_WIDTHS: tuple[float, ...] = (1, 2, 3, 4, 5, 6, 7, 8, 8.43, 9, 10, 11, 12, 13, 14, 16, 20)

# Fast-tier cap per (format, width) group; see capture/tiers.py.
DEFAULT_FAST_CAP = 15
# Suites that exist only as full-tier regression data.
FULL_ONLY: dict[str, int] = {"capture2023": 0, "capture2023_sample": 0}


class CellError(str):
    """An error value a formula produces (``#DIV/0!``); its ``value_type`` is ``error``."""

    __slots__ = ()

    def __repr__(self) -> str:
        return str.__repr__(str(self))


# a capture's underline label (the file's spelling) as xlformat's Font takes it
_FONT_UNDERLINES = {
    "singleAccounting": "single_accounting",
    "doubleAccounting": "double_accounting",
}


def font_underline(label: str | None) -> str | None:
    """A capture's underline label, the file's spelling, as ``xlformat.Font`` spells it."""
    return None if label is None else _FONT_UNDERLINES.get(label, label)


@dataclass(frozen=True, slots=True)
class CellFont:
    """A cell's own font, set on the cell instead of inheriting the workbook's Normal style."""

    name: str
    size: float
    bold: bool = False
    italic: bool = False
    family: int = 2
    """The font's ``<family val>`` (1 Roman, 2 Swiss, 3 Modern, 4 Script, 5 Decorative, 0 none);
    every suite wrote 2, as openpyxl does for Calibri, before the fallback capture varied it."""
    charset: int | None = None
    """The font's ``<charset val>``, or none written."""

    @property
    def label(self) -> str:
        """``Calibri 14``, ``Calibri 11 bold italic``: used in tags and measure files.

        A family other than 2 or a charset adds ``[family 1]`` or ``[family 2 charset 128]``.
        """
        style = " ".join(s for s, on in (("bold", self.bold), ("italic", self.italic)) if on)
        label = f"{self.name} {self.size:g}" + (f" {style}" if style else "")
        if self.family != 2 or self.charset is not None:
            extra = f" charset {self.charset}" if self.charset is not None else ""
            label += f" [family {self.family}{extra}]"
        return label


@dataclass(frozen=True, slots=True)
class Case:
    """One case before capture."""

    suite: str
    tag: str
    value: object
    format: str
    date1904: bool = False
    formula: str | None = None
    """When set (starting with ``=``), the cell holds this formula instead of ``value``; Excel
    evaluates it in IEEE arithmetic on open. ``value`` is then the double the formula denotes,
    and ``tag`` carries ``formula:`` plus the text, so the TSV schema is unchanged."""
    written: str | None = None
    """When set, the exact decimal text written into the file for a numeric cell. openpyxl's
    default is ``"%.16g"``, which denotes a different double for about half of all floats;
    ``repr(value)`` is the shortest text that denotes ``value`` exactly."""
    font: CellFont | None = None
    """When set, the cell's own font; otherwise the cell inherits the Normal style."""
    text_function: bool = False
    """When true, the cell holds ``TEXT`` of the value under the format, both read from the row
    of sheet ``inputs``, and stays General itself; its ``tag`` starts with ``text:``."""

    @property
    def value_type(self) -> str:
        """Type name as stored in the TSV; ``error`` for a :class:`CellError`."""
        return "error" if isinstance(self.value, CellError) else type(self.value).__name__

    @property
    def value_repr(self) -> str:
        """``repr`` of the value as stored in the TSV."""
        return repr(self.value)


@dataclass(frozen=True, slots=True)
class Suite:
    """A named list of cases plus the widths they are captured at.

    ``widths`` holds ``None`` for the width-less clipboard capture and numbers for
    ``string value`` reads at that Excel column width. ``measure`` asks the capture to autofit
    each distinct (value, format, cell font) in its own column and record Excel's own width
    for it.

    With ``width_source="file"`` the widths are written into the file as ``<col width>`` by
    openpyxl instead of being set in dialog units by the script, ``None`` meaning a column
    without a ``<col>`` entry, and the script only reads back what Excel made of them.
    ``sheet_format`` sets attributes of ``<sheetFormatPr>`` (``baseColWidth``,
    ``defaultColWidth``). A ``probe`` suite writes under ``capture/build/probes/`` instead of
    ``tests/captures/``: its rows are evidence for a model not yet built, not test data.
    """

    name: str
    cases: tuple[Case, ...]
    widths: tuple[float | None, ...] = (None,)
    measure: bool = False
    colors: bool = False  # read each width-less cell's display-format font color (slow loop)
    font_size: int | None = None  # Normal style font size for the workbook (openpyxl default 11)
    font_name: str = "Calibri"  # Normal style font family
    width_source: Literal["dialog", "file"] = "dialog"
    sheet_format: tuple[tuple[str, float], ...] = ()  # <sheetFormatPr> attributes to set
    probe: bool = False
    show_zeros: bool = True  # False writes <sheetView showZeros="0">
    merged: tuple[tuple[float, ...], ...] = ()
    """One block per entry of ``widths``: the ``<col width>`` of the columns merged across each
    row. ``widths`` then holds each block's total points, and ``width_source`` is ``file``."""
    date1904: bool = False
    fast_cap: int = DEFAULT_FAST_CAP  # rows per (format, width) in the fast tier; 0 = full only
    region: str | None = None  # the region Excel runs in (``de-DE``); None is en-US


def capture2023_sample(step: int = 45) -> Suite:
    """Every ``step``-th row of the 2023 capture, for validating the pipeline against it."""
    _, rows = read_rows(ROOT / "tests" / "captures" / "capture2023.tsv.gz")
    cases = tuple(
        Case("capture2023_sample", "legacy", row.value, row.format_string) for row in rows[::step]
    )
    return Suite("capture2023_sample", cases, fast_cap=0)


def capture2026() -> Suite:
    """All 89,680 cases of the 2023 capture, rebuilt with exact number texts.

    Kept permanently next to ``capture2023``: the diff between the two measures Excel version
    drift and the effect of the 16-digit texts the 2023 workbook was written with.
    """
    _, rows = read_rows(ROOT / "tests" / "captures" / "capture2023.tsv.gz")
    cases = tuple(Case("capture2026", "legacy", row.value, row.format_string) for row in rows)
    return Suite("capture2026", cases, fast_cap=0)


_GENERAL_VALUES: tuple[tuple[str, object], ...] = (
    ("int-1digit", 1),
    ("int-2digits", 12),
    ("int-3digits", 123),
    ("int-5digits", 12345),
    ("int-8digits", 12345678),
    ("int-10digits", 1234567890),
    ("int-11digits", 12345678901),
    ("int-12digits", 123456789012),
    ("int-15digits", 123456789012345),
    ("int-16digits", 1234567890123456),
    ("int-1e15", 1000000000000000),
    ("int-1e11", 100000000000),
    ("int-neg-8digits", -12345678),
    ("int-neg-12digits", -123456789012),
    ("int-zero", 0),
    ("dec-short", 1.5),
    ("dec-2places", 12.34),
    ("dec-3places", 123.456),
    ("dec-4places", 1234.5678),
    ("dec-many", 1234567.891),
    ("dec-11chars", 123456.7891),
    ("dec-long-mantissa", 12345.6789012345),
    ("dec-pi", 3.14159265358979),
    ("dec-third", 1 / 3),
    ("dec-two-thirds", 2 / 3),
    ("dec-neg", -1234567.891),
    ("dec-neg-short", -1.5),
    ("tie-2.5", 2.5),
    ("tie-9.5", 9.5),
    ("tie-99.5", 99.5),
    ("tie-0.5", 0.5),
    ("tie-0.25", 0.25),
    ("tie-0.125", 0.125),
    ("frac-0.1", 0.1),
    ("frac-9places", 0.123456789),
    ("frac-10places", 0.1234567891),
    ("frac-0.05", 0.05),
    ("frac-neg-0.05", -0.05),
    ("frac-0.000123", 0.000123),
    ("frac-0.0001234567", 0.0001234567),
    ("frac-1e-5", 0.00001),
    ("frac-5e-5", 0.00005),
    ("frac-1.5e-7", 1.5e-7),
    ("frac-0.9999999999", 0.9999999999),
    ("dec-999.9999999", 999.9999999),
    ("general-sci-threshold", 99999999999.5),
    ("general-sci-just-below", 99999999999.4),
    ("general-sci-1.23457e11", 123457000000.0),
    ("huge-1e21", 1e21),
    ("huge-1e100", 1e100),
    ("huge-1.5e300", 1.5e300),
    ("tiny-1e-100", 1e-100),
    ("tiny-1e-300", 1e-300),
    ("neg-tiny", -1.5e-7),
    ("neg-huge", -1e100),
    ("text-long", "hello world text"),
    ("text-short", "abc"),
    ("bool-true", True),
)


def width_general() -> Suite:
    """General format at many column widths: digit reduction, scientific fallback, overflow."""
    cases = tuple(Case("width_general", tag, value, "General") for tag, value in _GENERAL_VALUES)
    return Suite("width_general", cases, widths=(None, *GENERAL_WIDTHS), measure=True)


def width_general14() -> Suite:
    """``width_general`` in a workbook whose Normal style is Calibri 14: Excel mode at a size
    that is neither openpyxl's 11 nor Excel for Mac's 12 (CAPTURING.md section 2 item 26)."""
    cases = tuple(Case("width_general14", tag, value, "General") for tag, value in _GENERAL_VALUES)
    return Suite(
        "width_general14", cases, widths=(None, *GENERAL_WIDTHS), measure=True, font_size=14
    )


_NUMERIC_VALUES: tuple[tuple[str, object], ...] = (
    ("zero", 0),
    ("one", 1),
    ("neg-one", -1),
    ("five", 5),
    ("nine", 9),
    ("ten", 10),
    ("ninety-nine", 99),
    ("hundred", 100),
    ("123", 123),
    ("neg-123", -123),
    ("999", 999),
    ("thousand", 1000),
    ("1234", 1234),
    ("neg-1234", -1234),
    ("12345", 12345),
    ("99999", 99999),
    ("100000", 100000),
    ("123456", 123456),
    ("neg-123456", -123456),
    ("1234567", 1234567),
    ("12345678", 12345678),
    ("123456789", 123456789),
    ("1234567890", 1234567890),
    ("12345678901", 12345678901),
    ("123456789012", 123456789012),
    ("16-digits", 1234567890123456),
    ("1e15", 10**15),
    ("1e16", 10**16),
    ("half", 0.5),
    ("neg-half", -0.5),
    ("1.5", 1.5),
    ("tie-2.5", 2.5),
    ("tie-0.125", 0.125),
    ("tie-0.375", 0.375),
    ("tie-1.0625", 1.0625),
    ("tie-0.25", 0.25),
    ("tie-0.75", 0.75),
    ("1.005", 1.005),
    ("1.015", 1.015),
    ("2.675", 2.675),
    ("9.995", 9.995),
    ("0.045", 0.045),
    ("0.055", 0.055),
    ("1234.5", 1234.5),
    ("1234.56", 1234.56),
    ("1234.567", 1234.567),
    ("1234.5678", 1234.5678),
    ("neg-1234.5678", -1234.5678),
    ("0.1", 0.1),
    ("0.01", 0.01),
    ("0.001", 0.001),
    ("neg-0.001", -0.001),
    ("neg-0.0001", -0.0001),
    ("neg-0.005", -0.005),
    ("0.005", 0.005),
    ("0.0049", 0.0049),
    ("0.0051", 0.0051),
    ("123.456", 123.456),
    ("9.915", 9.915),
    ("9.925", 9.925),
    ("0.123456789", 0.123456789),
    ("1234567.891", 1234567.891),
    ("99999.995", 99999.995),
    ("999.995", 999.995),
    ("0.9999", 0.9999),
    ("0.99999", 0.99999),
    ("1e-7", 1e-7),
    ("1e-10", 1e-10),
    ("123456789.123", 123456789.123),
    ("neg-999999.5", -999999.5),
    ("33.333333", 33.333333),
    ("66.666666", 66.666666),
    ("third", 1 / 3),
    ("two-thirds", 2 / 3),
    ("1e21", 1e21),
    ("1e100", 1e100),
    ("neg-1e-7", -1e-7),
    ("0.5e-3", 0.0005),
    ("12.5", 12.5),
    ("125", 125),
    ("1250", 1250),
    ("1500", 1500),
    ("1499.5", 1499.5),
    ("999999", 999999),
    ("1234567.5", 1234567.5),
    ("0.015", 0.015),
    ("0.025", 0.025),
    ("0.0", 0.0),
    ("text-abc", "abc"),
    ("text-empty", ""),
    ("text-digits", "123"),
    ("text-spaces", " x "),
    ("text-words", "Hello World"),
    ("bool-true", True),
    ("bool-false", False),
    ("none", None),
)

_NUMERIC_FORMATS: tuple[str, ...] = (
    "General",
    "0",
    "0.0",
    "0.00",
    "0.000",
    "#",
    "#.#",
    "#.##",
    "0.#",
    "0.0#",
    "0.##",
    "#,##0",
    "#,##0.0",
    "#,##0.00",
    "#,###",
    "#,###.##",
    "?.??",
    "???.???",
    "0,000",
    "#,##0,",
    "#,##0,,",
    "#,##0.0,",
    "0%",
    "0.0%",
    "0.00%",
    "0%%",
    "#,##0%",
    "00000",
    "000-00-0000",
    "###-####",
    "00000-0000",
    "(000) 000-0000",
    "$#,##0",
    "$#,##0.00",
    "$#,##0.00_);($#,##0.00)",
    "$#,##0_);[Red]($#,##0)",
    '"$"#,##0.00',
    '#,##0.00 "USD"',
    '"text"0',
    '0"text"',
    '0 "items"',
    '"Total: "0.00',
    'General"x"',
    "0 x",
    "[$€-2] #,##0.00",
    "[$€-x-euro2] #,##0.00_);[Red]([$€-x-euro2] #,##0.00)",
    "#,##0.00 [$€-x-euro1]",
    "0;-0",
    "0;(0)",
    "0;-0;0",
    "0;-0;;@",
    "0;;",
    "0;;;",
    '0;-0;"zero"',
    "0.00;[Red]-0.00",
    "[Red]0.00;[Blue]-0.00;[Green]0.00;[Magenta]@",
    ";;;",
    '"Yes";"Yes";"No"',
    '"pos";"neg";"zero";"text"',
    ";",
    "[>100]0.00;0",
    '[>=100]"big";"small"',
    '[<0]"neg";[>0]"pos";"zero"',
    '[=0]"zero";0.0',
    '[<>0]0.0;"nil"',
    '[>1000]#,##0,"K";#,##0',
    "[<=9999999]###-####;(###) ###-####",
    "[>100]0.00;0;@",
    "[Red][>5]0;[Blue]0",
    "0;[Red]0;@",
    "@",
    '@" units"',
    '"Name: "@',
    "@@",
    "(@)",
    "_(@_)",
    "*-@",
    "@*-",
    '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)',
    "_(0_)",
    "* 0",
    "0* ",
    "*x0.00",
    "0.00*x",
    "_-0_-",
    ".",
    ".0",
    "0.",
    ",0",
    "0,",
    "0.0,",
    "0,0",
    "0 0",
    "0-0",
    "0.0.0",
    '0 "and" 0',
    "\\0",
    "0.00000000000000000000",
    "0.000000000000000000000000000000",
    "[>100]0.00",
    "[>1]",
    "[<0]0.0",
    "[Red]General",
    "[Red]",
    "[Blue]0.00",
    "[Red]( General )",
    "[<5]0",
    "[<-5]0",
    "[<=-1]0",
    "[<=0]0",
    "[>-5]0",
    '[<0]"neg"',
    "[<0]0;0",
)


def numeric_core() -> Suite:
    """Number, General and text sections: placeholders, grouping, scaling, percent, literals,
    sections, conditions, sign handling, rounding ties."""
    cases = tuple(
        Case("numeric_core", tag, value, fmt)
        for fmt in _NUMERIC_FORMATS
        for tag, value in _NUMERIC_VALUES
    )
    return Suite("numeric_core", cases)


def _t(h: int, m: int, s: float) -> float:
    """Fraction of a day for a time of day."""
    return (h * 3600 + m * 60 + s) / 86400


_DATETIME_VALUES: tuple[tuple[str, object], ...] = (
    ("serial-0", 0),
    ("serial-1", 1),
    ("serial-2", 2),
    ("serial-59", 59),
    ("serial-60", 60),
    ("serial-61", 61),
    ("serial-62", 62),
    ("serial-100", 100),
    ("serial-365", 365),
    ("serial-366", 366),
    ("serial-1000", 1000),
    ("y2000", 36526),
    ("y2000-12-31", 36891),
    ("y2023", 44927),
    ("y2023-noon", 44927.5),
    ("y2023-12-31", 45291),
    ("max", 2958465),
    ("max-noon", 2958465.5),
    ("max-23:59:59.5", 2958465 + _t(23, 59, 59.5)),
    ("max-23:59:59.999", 2958465 + _t(23, 59, 59.999)),
    ("max+1", 2958466),
    ("max+35", 2958500),
    ("neg-1", -1),
    ("neg-half", -0.5),
    ("neg-tiny", -1e-9),
    ("noon", 0.5),
    ("just-before-noon", _t(11, 59, 59.5)),
    ("11:59:59.4", _t(11, 59, 59.4)),
    ("23:59:59.5", _t(23, 59, 59.5)),
    ("23:59:59.4", _t(23, 59, 59.4)),
    ("23:59:59.999", _t(23, 59, 59.999)),
    ("23:59:59.9995", _t(23, 59, 59.9995)),
    ("23:59:30", _t(23, 59, 30)),
    ("23:59:29.5", _t(23, 59, 29.5)),
    ("00:00:30", _t(0, 0, 30)),
    ("00:00:29.5", _t(0, 0, 29.5)),
    ("12:00:00.5", _t(12, 0, 0.5)),
    ("1h", _t(1, 0, 0)),
    ("1h30", _t(1, 30, 0)),
    ("1min", _t(0, 1, 0)),
    ("1s", _t(0, 0, 1)),
    ("59.5s", _t(0, 0, 59.5)),
    ("36h", 1.5),
    ("42h", 1.75),
    ("60h", 2.5),
    ("100d-12h", 100.5),
    ("0.1", 0.1),
    ("0.123456789", 0.123456789),
    ("45000.123456789", 45000.123456789),
    ("third", 1 / 3),
    ("y1900-02-28-noon", 59.5),
    ("y1900-02-29-noon", 60.5),
    ("y1900-03-01-noon", 61.5),
    ("text", "abc"),
    ("bool", True),
)

_DATETIME_FORMATS: tuple[str, ...] = (
    "m/d/yy",
    "m/d/yyyy",
    "d-mmm-yy",
    "dddd, mmmm d, yyyy",
    "yyyy-mm-dd",
    "yy",
    "yyyy",
    "e",
    "mmm",
    "mmmm",
    "mmmmm",
    "ddd",
    "dddd",
    "d",
    "dd",
    "h",
    "hh",
    "h:m",
    "m:s",
    "mm",
    "d-m-yy",
    "h m s",
    "h:mm",
    "h:mm:ss",
    "hh:mm:ss",
    "h:mm AM/PM",
    "h:mm:ss AM/PM",
    "h AM/PM",
    "h A/P",
    "h am/pm",
    "h a/p",
    "hh:mm am/pm",
    "ss",
    "ss.0",
    "ss.00",
    "ss.000",
    "s",
    "s.0",
    "mm:ss.000",
    "[h]:mm:ss",
    "[h]",
    "[hh]",
    "[m]",
    "[mm]:ss",
    "[s]",
    "[ss]",
    "[h]:mm",
    "[m]:ss.00",
    "yyyy-mm-dd hh:mm:ss.000",
    "m/d/yy h:mm",
    "[$-F800]",
    "[$-F400]",
    "[$-F800]dddd, mmmm dd, yyyy",
    "[$-x-sysdate]",
    "[$-x-systime]",
    "dddd dd mmmm yyyy",
    "mmmm yyyy",
    "yyyymmdd",
    "hhmmss",
    'h"h" mm"m"',
    'd"th" mmm',
    "yyyy-mm-dd;@",
    'm/d/yy;"neg"',
    "[Red]m/d/yy;[Blue]General",
    "m/d/yy General",
    "General h:mm",
)


def datetime_suite() -> Suite:
    """Dates and times in the 1900 system: leap quirk, limits, rounding, elapsed, AM/PM."""
    cases = tuple(
        Case("datetime", tag, value, fmt)
        for fmt in _DATETIME_FORMATS
        for tag, value in _DATETIME_VALUES
    )
    return Suite("datetime", cases)


_DATE1904_VALUES: tuple[tuple[str, object], ...] = (
    ("serial-0", 0),
    ("serial-1", 1),
    ("serial-59", 59),
    ("serial-60", 60),
    ("serial-61", 61),
    ("serial-365", 365),
    ("serial-366", 366),
    ("serial-1461", 1461),
    ("serial-1462", 1462),
    ("neg-1", -1),
    ("neg-2", -2),
    ("neg-365", -365),
    ("neg-1462", -1462),
    ("neg-1463", -1463),
    ("neg-half", -0.5),
    ("neg-1.5", -1.5),
    ("neg-quarter", -0.25),
    ("neg-tiny", -0.0001),
    ("y2023", 44927 - 1462),
    ("max", 2958465 - 1462),
    ("max+1", 2958466 - 1462),
    ("noon", 0.5),
    ("36h", 1.5),
    ("leap-period-1900", -1462 + 59),
)

_DATE1904_FORMATS: tuple[str, ...] = (
    "m/d/yyyy",
    "dddd, mmmm d, yyyy",
    "yyyy-mm-dd",
    "h:mm",
    "h:mm:ss",
    "[h]:mm:ss",
    "hh:mm",
    "mm:ss",
    "[m]",
    "General",
    "0.00",
    "yyyy-mm-dd hh:mm:ss",
    "h:mm AM/PM",
    "-h:mm",
)


def date1904() -> Suite:
    """The 1904 date system, in its own workbook with ``date 1904`` switched on."""
    cases = tuple(
        Case("date1904", tag, value, fmt, date1904=True)
        for fmt in _DATE1904_FORMATS
        for tag, value in _DATE1904_VALUES
    )
    return Suite("date1904", cases, date1904=True)


_COND_FORMATS: tuple[str, ...] = (
    '[=0]"zero";0',
    '[=0]"zero";0.0',
    "[<=0]0",
    "[<=0]0.0",
    "[<0]0",
    "[<1]0",
    "[>=-1]0",
    "[<=0]0;0",
    "0;[<=0]0",
    '[>0]0;"neg"',
    '[<>0]0;"zero"',
)
_COND_VALUES: tuple[tuple[str, object], ...] = tuple(
    (f"{'neg-' if v < 0 else ''}{abs(v)}", v)
    for v in (
        0,
        0.001,
        -0.001,
        0.05,
        -0.05,
        0.4,
        -0.4,
        0.5,
        -0.5,
        0.6,
        -0.6,
        1e-7,
        -1e-7,
        1,
        -1,
        0.95,
        -0.95,
    )
)


def conditions_rounding() -> Suite:
    """Does a condition see the value before or after rounding to the section's precision?"""
    cases = tuple(
        Case("conditions_rounding", tag, value, fmt)
        for fmt in _COND_FORMATS
        for tag, value in _COND_VALUES
    )
    return Suite("conditions_rounding", cases)


_CLOCK_TIMES: tuple[tuple[int, int, float], ...] = (
    (0, 0, 0.5),
    (0, 0, 29.5),
    (0, 0, 59.5),
    (0, 59, 59.5),
    (1, 0, 0.5),
    (6, 30, 30.5),
    (11, 59, 59.5),
    (12, 0, 0.5),
    (23, 59, 59.5),
    (23, 59, 29.5),
)


def _clock_values() -> list[tuple[str, object]]:
    """Times at .5-second boundaries built four ways, so the doubles differ in the last bits."""
    out: list[tuple[str, object]] = []
    for h, m, sec in _CLOCK_TIMES:
        label = f"{h:02d}:{m:02d}:{sec:04.1f}"
        out.append((f"{label}-total", (h * 3600 + m * 60 + sec) / 86400))
        out.append((f"{label}-sum", h / 24 + m / 1440 + sec / 86400))
        out.append((f"{label}-nested", ((h * 60 + m) * 60 + sec) / 86400))
        out.append((f"{label}-day44927", 44927 + (h * 3600 + m * 60 + sec) / 86400))
    return out


def _clock_formulas() -> list[str]:
    """Excel expressions (without ``=``) for ``_clock_values`` in the same order.

    Each literal has at most 15 significant digits and each expression performs the same IEEE
    operations in the same order as the Python construction, so it denotes the same double.
    """
    out: list[str] = []
    for h, m, sec in _CLOCK_TIMES:
        out.append(f"({h}*3600+{m}*60+{sec})/86400")
        out.append(f"{h}/24+{m}/1440+{sec}/86400")
        out.append(f"(({h}*60+{m})*60+{sec})/86400")
        out.append(f"44927+({h}*3600+{m}*60+{sec})/86400")
    return out


_LEAK_SERIALS: tuple[int, ...] = (
    0,
    1,
    2,
    10,
    50,
    100,
    200,
    365,
    366,
    500,
    1000,
    2000,
    3000,
    5000,
    7000,
    10000,
    15000,
    20000,
    25000,
    30000,
    36526,
    40000,
    44927,
    45000,
    50000,
    60000,
    80000,
    100000,
    200000,
    500000,
    1000000,
    2000000,
    2958465,
)


def clock_boundaries() -> Suite:
    """Half-second boundaries under second formats, and the General leak across serials."""
    cases = [
        Case("clock_boundaries", tag, value, fmt)
        for fmt in ("ss", "[mm]:ss", "h:mm:ss")
        for tag, value in _clock_values()
    ]
    for serial in _LEAK_SERIALS:
        cases.append(Case("clock_boundaries", f"leak-{serial}", serial, "m/d/yy General"))
        cases.append(Case("clock_boundaries", f"leak-{serial}.5", serial + 0.5, "m/d/yy General"))
    return Suite("clock_boundaries", tuple(cases))


_SCI_VALUES: tuple[tuple[str, object], ...] = (
    ("zero", 0),
    ("one", 1),
    ("neg-one", -1),
    ("ten", 10),
    ("hundred", 100),
    ("thousand", 1000),
    ("123", 123),
    ("1234.5", 1234.5),
    ("123456.5", 123456.5),
    ("neg-123456.5", -123456.5),
    ("0.5", 0.5),
    ("0.0123", 0.0123),
    ("0.000123", 0.000123),
    ("1e-5", 1e-5),
    ("1e-7", 1e-7),
    ("1e-10", 1e-10),
    ("1e-30", 1e-30),
    ("1.5e-30", 1.5e-30),
    ("1e-100", 1e-100),
    ("1e-300", 1e-300),
    ("1e15", 1e15),
    ("1e21", 1e21),
    ("1e100", 1e100),
    ("1.5e300", 1.5e300),
    ("neg-1e100", -1e100),
    ("9.95", 9.95),
    ("9.995", 9.995),
    ("99.95", 99.95),
    ("999.95", 999.95),
    ("9999.5", 9999.5),
    ("99999.5", 99999.5),
    ("999999.5", 999999.5),
    ("0.995", 0.995),
    ("0.0995", 0.0995),
    ("9.5", 9.5),
    ("95", 95),
    ("950", 950),
    ("0.95", 0.95),
    ("0.095", 0.095),
    ("1234567.891", 1234567.891),
    ("123451234512345.5", 123451234512345.5),
    ("0.1234512345123456", 0.1234512345123456),
    ("12", 12),
    ("120", 120),
    ("1200", 1200),
    ("12000", 12000),
    ("120000", 120000),
    ("1.2", 1.2),
    ("0.12", 0.12),
    ("0.012", 0.012),
    ("neg-0.0123", -0.0123),
    ("neg-0.5", -0.5),
    ("tie-2.5", 2.5),
    ("tie-0.125", 0.125),
    ("third", 1 / 3),
    ("two-thirds", 2 / 3),
    ("pi", 3.14159265358979),
    ("e", 2.718281828459045),
    ("text", "abc"),
    ("bool", True),
)
_SCI_FORMATS: tuple[str, ...] = (
    "0.00E+00",
    "0.00E-00",
    "0.E+00",
    "0E+0",
    "0E+00",
    "#.#E+#",
    "#.##E+##",
    "##0.0E+0",
    "##0.00E+00",
    "000.0E+0",
    "#,##0.0E+0",
    "0.00E+00;[Red]-0.00E+00",
    "0.000E+000",
    "\\E0.00E+00",
    '0.00E+00" units"',
    "0.0%E+0",
)


def scientific() -> Suite:
    """Scientific sections: mantissa digit rule, exponent padding and sign, zero, carries."""
    cases = tuple(
        Case("scientific", tag, value, fmt) for fmt in _SCI_FORMATS for tag, value in _SCI_VALUES
    )
    return Suite("scientific", cases)


_FRACTION_VALUES: tuple[tuple[str, object], ...] = tuple(
    [(f"n32-{k}", k / 32) for k in range(1, 32)]
    + [(f"n64-{k}", k / 64) for k in (1, 3, 5, 31, 33, 63)]
    + [
        ("zero", 0),
        ("one", 1),
        ("two", 2),
        ("neg-one", -1),
        ("half", 0.5),
        ("neg-half", -0.5),
        ("third", 1 / 3),
        ("two-thirds", 2 / 3),
        ("seventh", 1 / 7),
        ("tenth", 0.1),
        ("0.15", 0.15),
        ("1.15", 1.15),
        ("4.15", 4.15),
        ("0.123", 0.123),
        ("1234.51", 1234.51),
        ("0.499", 0.499),
        ("0.4999", 0.4999),
        ("0.501", 0.501),
        ("0.5001", 0.5001),
        ("0.9999", 0.9999),
        ("0.99999", 0.99999),
        ("1.0001", 1.0001),
        ("0.0001", 0.0001),
        ("0.001", 0.001),
        ("0.01", 0.01),
        ("0.05", 0.05),
        ("0.95", 0.95),
        ("0.995", 0.995),
        ("0.9995", 0.9995),
        ("2.5", 2.5),
        ("12.75", 12.75),
        ("123.456", 123.456),
        ("1234.5678", 1234.5678),
        ("neg-1234.5678", -1234.5678),
        ("pi", 3.14159265358979),
        ("e", 2.718281828459045),
        ("sqrt2", 1.4142135623730951),
        ("99999.5", 99999.5),
        ("999999.5", 999999.5),
        ("1234567.891", 1234567.891),
        ("1e9+0.5", 1e9 + 0.5),
        ("12345678901.25", 12345678901.25),
        ("1e14+0.5", 1e14 + 0.5),
        ("123451234512345.5", 123451234512345.5),
        ("1e15", 1e15),
        ("1e16", 1e16),
        ("0.03125", 0.03125),
        ("0.015625", 0.015625),
        ("0.0078125", 0.0078125),
        ("1/1000", 0.001),
        ("999/1000", 0.999),
        ("1/999", 1 / 999),
        ("1/99", 1 / 99),
        ("1/9", 1 / 9),
        ("5/9", 5 / 9),
        ("8/9", 8 / 9),
        ("0.11", 0.11),
        ("0.51", 0.51),
        ("0.91", 0.91),
        ("0.19", 0.19),
        ("0.59", 0.59),
        ("0.99", 0.99),
        ("1.5", 1.5),
        ("neg-1.5", -1.5),
        ("neg-0.03125", -0.03125),
        ("neg-0.0001", -0.0001),
        ("text", "abc"),
        ("bool", True),
    ]
)
_FRACTION_FORMATS: tuple[str, ...] = (
    "# ?/?",
    "# ??/??",
    "# ???/???",
    "?/?",
    "??/??",
    "0/0",
    "#/#",
    "# 0/0",
    "0 0/0",
    "# ?/2",
    "# ?/4",
    "# ?/8",
    "# ??/16",
    "# ?/10",
    "# ??/100",
    "# ???/1000",
    "#,##0 ?/?",
    '# ?/?" units"',
    "[Red]# ?/?;[Blue]-# ?/?",
    "# ?/?;(# ?/?)",
    "?/?%",
)


def fraction() -> Suite:
    """Fraction sections: free and fixed denominators, zero fraction display, whole parts."""
    cases = tuple(
        Case("fraction", tag, value, fmt)
        for fmt in _FRACTION_FORMATS
        for tag, value in _FRACTION_VALUES
    )
    return Suite("fraction", cases)


def _around(base: float, fractions: tuple[str, ...]) -> list[tuple[str, float]]:
    return [(f"{int(base)}+{f}", float(f"{int(base)}{f}")) for f in fractions]


_ROUNDING_FRACTIONS: tuple[str, ...] = (
    ".25",
    ".4999",
    ".5",
    ".5001",
    ".51",
    ".52",
    ".53",
    ".54",
    ".55",
    ".56",
    ".57",
    ".58",
    ".59",
    ".75",
)


def _rounding_values() -> list[tuple[str, float]]:
    fr = _ROUNDING_FRACTIONS
    return (
        _around(12345123451234, fr)  # 14 integer digits + decimals
        + _around(123451234512345, fr)  # 15 integer digits
        + _around(1234512345123455, fr)  # 16 integer digits
        + [
            ("99999999999999+.5", 99999999999999.5),
            ("999999999999999+.5", 999999999999999.5),
            ("9999999999999999+.5", 9999999999999999.5),
        ]
    )


def _rounding_formulas() -> list[str]:
    """Excel expressions for ``_rounding_values`` in the same order, literals of 15 digits.

    A 16-digit integer part is written as a 15-digit literal times ten plus a one-digit
    whole and the fraction; the sum is exact or rounds to the same double as the constant
    (checked by ``clock_formulas``).
    """
    fr = _ROUNDING_FRACTIONS
    return (
        [f"12345123451234+0{f}" for f in fr]
        + [f"123451234512345+0{f}" for f in fr]
        + [f"123451234512345*10+5{f}" for f in fr]
        + ["99999999999999+0.5", "999999999999999+0.5", "999999999999999*10+9.5"]
    )


def _python_value(expr: str) -> float:
    """Evaluate a formula expression with Python floats (only ``+ * /`` and literals occur)."""
    expr = expr.replace(" ", "")
    for ch in expr:
        if ch not in "0123456789.+*/()":
            msg = f"unexpected character {ch!r} in {expr}"
            raise ValueError(msg)
    return float(eval(expr))  # a vetted arithmetic expression: digits and + * / ( ) only


def rounding_15digit() -> Suite:
    """The discriminating grid for Excel's 15-significant-digit tie rule.

    Evidence for CAPTURING.md section 2 item 8.
    """
    cases = tuple(
        Case("rounding_15digit", tag, value, fmt)
        for fmt in ("0", "0.0", "0.00")
        for tag, value in _rounding_values()
    )
    return Suite("rounding_15digit", cases)


def clock_formulas() -> Suite:
    """Boundary values as constants and as formulas, to test Excel's xlsx number parsing.

    Hypothesis, since disproved (CAPTURING.md section 2 items 15 and 16): Excel's parser for
    numbers in the file is not correctly rounded, so a 16- or 17-digit decimal written by
    openpyxl can become a double one ulp from Python's, which decides the displayed digit at .5
    boundaries. A formula
    is evaluated by Excel in IEEE arithmetic, so its double is known exactly. Every value here
    appears as the constant and as a formula with the ``formula:`` tag.
    """
    cases: list[Case] = []

    def pair(tag: str, value: float, fmt: str, expr: str) -> None:
        if _python_value(expr) != value:
            msg = f"{expr} evaluates to {_python_value(expr)!r}, not {value!r}"
            raise ValueError(msg)
        cases.append(Case("clock_formulas", tag, value, fmt))
        cases.append(Case("clock_formulas", f"formula:={expr}", value, fmt, formula=f"={expr}"))

    for fmt in ("ss", "[mm]:ss", "h:mm:ss"):
        for (tag, value), expr in zip(_clock_values(), _clock_formulas(), strict=True):
            assert isinstance(value, float)
            pair(tag, value, fmt, expr)
    for serial in _LEAK_SERIALS:
        pair(f"leak-{serial}", float(serial), "m/d/yy General", str(serial))
        pair(f"leak-{serial}.5", serial + 0.5, "m/d/yy General", f"{serial}+0.5")
    for fmt in ("0", "0.0", "0.00"):
        for (tag, value), expr in zip(_rounding_values(), _rounding_formulas(), strict=True):
            pair(tag, value, fmt, expr)
    return Suite("clock_formulas", tuple(cases))


_PARSER_MISC: tuple[float, ...] = (
    0.1234512345123456,
    0.27118634259259256,
    1 / 3,
    2 / 3,
    0.1,
    0.3,
    1e-7,
    123456.7891,
    12345.6789012345,
    3.14159265358979,
    0.000123,
    44927.5,
    2958465.9999942128,
    0.9999999999,
    1.5e-7,
)


def _bits(x: float) -> tuple[int, int, int]:
    """(exp, high, low): ``x * 2**exp`` is an integer in [2**52, 2**53); its top and low 30 bits."""
    if x <= 0:
        msg = "positive values only"
        raise ValueError(msg)
    exp = 52 - math.floor(math.log2(x))
    m = int(x * 2.0**exp)
    assert 2**52 <= m < 2**53
    assert m == x * 2.0**exp
    return exp, m >> 30, m & (2**30 - 1)


def parser_check() -> Suite:
    """Read back the double Excel loaded for a decimal text, bit-exactly.

    Each value is written twice: as openpyxl's default ``%.16g`` text (case value: the double
    that text denotes) and as ``repr`` (17 digits, denotes the Python double). Two formula rows
    follow each value cell: ``INT(B*2^P/2^30)`` and ``B*2^P - INT(B*2^P/2^30)*2^30``, the high
    and low bits of the significand, exact in IEEE arithmetic and shown exactly by ``General``.
    A row fails only if Excel's parser gave a different double from a correctly rounded one.
    """
    values: list[tuple[str, float]] = []
    for (tag, v), _expr in zip(_clock_values(), _clock_formulas(), strict=True):
        assert isinstance(v, float)
        values.append((tag, v))
    values += _rounding_values()
    values += [(f"misc-{v!r}", v) for v in _PARSER_MISC]
    cases: list[Case] = []
    for tag, v in values:
        for form, text in (("g16", f"{v:.16g}"), ("repr", repr(v))):
            x = float(text)
            row = len(cases) + 1
            exp, high, low = _bits(x)
            cases.append(Case("parser_check", f"{form}:{tag}", x, "General", written=text))
            f_high = f"=INT(B{row}*2^{exp}/2^30)"
            f_low = f"=B{row}*2^{exp}-INT(B{row}*2^{exp}/2^30)*2^30"
            cases.append(Case("parser_check", f"formula:{f_high}", high, "General", formula=f_high))
            cases.append(Case("parser_check", f"formula:{f_low}", low, "General", formula=f_low))
    return Suite("parser_check", tuple(cases), fast_cap=0)


_LONE_ZERO_FORMATS: tuple[str, ...] = (
    "[<=0]0",
    "[<=0]0.0",
    "[<=0]0;[>1]0",
    "[<=0.5]0",
    "[<=0.1]0",
    "[<>0]0",
    '[=0]"zero";0',
    "[<0]0",
    "[<=0]0;0",
    "[<=-0.2]0",
    "[>=-1]0",
    "[<=0]0.00;[>1]0.00",
)
_LONE_ZERO_VALUES: tuple[tuple[str, object], ...] = (
    ("neg-0.3", -0.3),
    ("neg-0.04", -0.04),
    ("neg-0.001", -0.001),
    ("neg-0.5", -0.5),
    ("neg-0.6", -0.6),
    ("neg-1", -1),
    ("zero", 0),
    ("pos-0.3", 0.3),
)


def lone_zero() -> Suite:
    """The re-render model for negatives that round to zero (CAPTURING.md section 2 item 17).

    Excel renders a negative as its magnitude plus a minus sign; when the magnitude renders as
    zero it renders the positive magnitude again from section selection onward. Captured with
    -0.3: ``[<=0]0;[>1]0`` shows a ``#`` run (both conditions fail after the re-render),
    ``[<=0.5]0`` shows ``0``, ``[<=0.1]0`` shows ``0.3``, ``[<>0]0`` and ``[=0]"zero";0`` show
    ``0``; ``[<=0]0.0`` with -0.04 shows ``0.04``.
    """
    cases = tuple(
        Case("lone_zero", tag, value, fmt)
        for fmt in _LONE_ZERO_FORMATS
        for tag, value in _LONE_ZERO_VALUES
    )
    return Suite("lone_zero", cases)


_SELECTION_FORMATS: tuple[str, ...] = (
    "[<=0]0;[>1]0;0.0",  # two conditions that fail, then an unconditioned third section
    "0;[>1]0",  # unconditioned first section, conditioned second
    "[>1]0;0;0.0",  # failing condition, "everything else" second, a third section
    "0;[>1]0;0.0",
    '[<=0]0;[>1]0;"else"',
)
_SELECTION_VALUES: tuple[tuple[str, object], ...] = (
    ("neg-0.3", -0.3),
    ("neg-0.5", -0.5),
    ("neg-2", -2),
    ("zero", 0),
    ("pos-0.3", 0.3),
    ("pos-0.5", 0.5),
    ("pos-1.5", 1.5),
    ("pos-2", 2),
)


def selection_fallback() -> Suite:
    """Section selection when conditions fail and more sections follow.

    Evidence for CAPTURING.md section 2 item 19.
    """
    cases = tuple(
        Case("selection_fallback", tag, value, fmt)
        for fmt in _SELECTION_FORMATS
        for tag, value in _SELECTION_VALUES
    )
    return Suite("selection_fallback", cases)


_COLOR_NAMES: tuple[str, ...] = (
    "Black",
    "White",
    "Red",
    "Green",
    "Blue",
    "Yellow",
    "Magenta",
    "Cyan",
)


def colors() -> Suite:
    """Section colors: the eight names, Color1..56, color in later sections, with conditions."""
    cases: list[Case] = []

    def add(tag: str, value: object, fmt: str) -> None:
        cases.append(Case("colors", tag, value, fmt))

    signs: tuple[tuple[str, object], ...] = (("pos", 1), ("neg", -1), ("zero", 0))
    for name in _COLOR_NAMES:
        for tag, v in signs:
            add(f"name-{name}-{tag}", v, f"[{name}]0")
    for i in range(1, 57):
        add(f"index-{i}", 1, f"[Color{i}]0")
    for i in (1, 8, 9, 10, 17, 25, 33, 41, 49, 56):
        add(f"index-{i}-neg", -1, f"[Color{i}]0")
    add("spelling-lower-space", 1, "[color 3]0")
    add("spelling-upper", 1, "[COLOR3]0")
    for fmt in (
        "0;[Red]-0",
        "0;[Red]-0;[Blue]0",
        "0;0;[Green]0",
        "[Blue]0;[Red]-0;[Green]0;[Magenta]@",
    ):
        for tag, v in (*signs, ("text", "abc")):
            add(f"sections-{tag}", v, fmt)
    for fmt in (
        "[Red][<0]0;[Blue]0",
        "[<0][Red]0;0",
        "[Blue][>100]0;[Green][>10]0;[Red]0",
        '[Green][=0]"zero";[Red]0',
    ):
        for v in (-5, 0, 5, 50, 500):
            add(f"cond-{v}", v, fmt)
    for v in ("abc", 1, True):
        add("text-section", v, "0;-0;0;[Magenta]@")
    for v in ("abc", 5):
        add("text-only", v, "[Cyan]@")
    for v in (1, "abc", True):
        add("general-colored", v, "[Red]General")
    for v in (1, -1, "abc"):
        add("color-alone", v, "[Red]")
    for v in (1, -1):
        add("empty-colored", v, "[Red];[Blue]")
    for fmt in ("[Red]0.00E+00", "[Red]# ?/?", "[Red]m/d/yy", "[Red][h]:mm", "[Blue]0%"):
        for v in (1234.5, -1234.5):
            add("kinds", v, fmt)
    for fmt in ("0", "General", "0.00;-0.00", "@"):
        for tag, v in (*signs, ("text", "abc")):
            add(f"control-{tag}", v, fmt)
    for v in (-0.3, -1, 0.3):
        add("rerender", v, "[Red][<=0]0;[Blue]0")  # does the re-rendered 0.3 take the blue section?
    return Suite("colors", tuple(cases), colors=True)


_TIE_FORMATS: dict[int, str] = {
    10: "# ?/10",
    100: "# ??/100",
    1000: "# ???/1000",
    16: "# ??/16",
    7: "# ?/7",
    3: "# ?/3",
    2: "# ?/2",
    4: "# ?/4",
    8: "# ?/8",
    32: "# ??/32",
}
_TIE_WHOLES: tuple[int, ...] = (0, 1, 12, 1000)
_TIE_TARGETS: tuple[float, ...] = (0.25, 0.5, 1.0, 1.5, 2.0, 4.0, 8.0)


def _ulp_distance(x: float, whole: int, k: int, d: int) -> float:
    """Signed distance of ``(x - whole) * d`` below ``k + 0.5``, in ulps of ``k + 0.5``."""
    frac = Decimal(x) - whole
    return float((Decimal(k) + Decimal("0.5") - frac * d) / Decimal(math.ulp(k + 0.5)))


def _near_half_steps(d: int, whole: int) -> list[tuple[str, float]]:
    """Doubles whose fraction part times ``d`` sits close to a half step, by ulp distance.

    For every numerator ``k`` the doubles around ``whole + (k + 0.5) / d`` are measured; for
    each target distance (both signs) the closest achieved one is kept, so the tag records
    where the value really sits. Whole parts above zero reach only coarse distances.
    """
    found: list[tuple[float, float, int]] = []
    ks = range(d) if d <= 100 else range(0, d, 37)
    for k in ks:
        x = whole + (k + 0.5) / d
        for _ in range(6):
            x = math.nextafter(x, -math.inf)
        for _ in range(13):
            if math.floor(x) == whole:
                found.append((_ulp_distance(x, whole, k, d), x, k))
            x = math.nextafter(x, math.inf)
    out: dict[float, tuple[str, float]] = {}
    for target in _TIE_TARGETS:
        for sign in (1, -1):
            t = sign * target
            dist, x, k = min(found, key=lambda f: abs(f[0] - t))
            if abs(dist - t) <= max(0.15, 0.5 * target) and x not in out:
                out[x] = (f"D{d}-W{whole}-k{k}-{dist:+.3f}ulp", x)
    return list(out.values())


def fraction_ties() -> Suite:
    """Where Excel rounds the fixed-denominator numerator (CAPTURING.md section 2 item 22).

    Values whose fraction part times the denominator sits a measured number of ulps below or
    above a half step, plus exact binary ties, written with exact texts.
    """
    cases: list[Case] = []
    for d in (10, 100, 1000, 16, 7, 3):
        for whole in _TIE_WHOLES:
            for tag, x in _near_half_steps(d, whole):
                cases.append(Case("fraction_ties", tag, x, _TIE_FORMATS[d]))
    for d in (2, 4, 8, 16, 32):
        for whole in _TIE_WHOLES:
            for k in sorted({0, 1, d - 1}):
                x = whole + (k + 0.5) / d
                assert Decimal(x) == Decimal(whole) + (Decimal(2 * k + 1) / (2 * d))
                cases.append(Case("fraction_ties", f"tie-D{d}-W{whole}-k{k}", x, _TIE_FORMATS[d]))
    return Suite("fraction_ties", tuple(cases))


_FILL_WIDTHS: tuple[float, ...] = (3, 6, 9, 12)
_FILL_FORMATS: tuple[str, ...] = (
    "0",
    "00",
    "000000",
    "0000000000",
    "0.0",
    "0.00",
    "0.000000",
    "0*0",
    "*00",
    "0.00*0",
    "*00.00",
    "0*00*0",
    "0*0;0*0",
    "0*0;-0*0;0*0;@*0",
    "00*0",
    "0000*0",
    "0.0*0",
    "000.000",
    "0_)",
    "0_)0",
    "_(0",
    "0*0_)",
    "yyyymmdd",
    "yyyy",
    "hhmmss",
    "[hh]",
    "General",
    "@",
    "@*0",
    "0;0;0;@*0",
)
_FILL_VALUES: tuple[tuple[str, object], ...] = (
    ("zero", 0),
    ("one-digit", 7),
    ("two-digits", 12),
    ("four-digits", 1234),
    ("six-digits", 123456),
    ("seven-and-half", 1234567.5),
    ("negative", -1234),
    ("half", 0.5),
    ("eleven-digits", 12345678901),
    ("text", "ab"),
    ("bool", True),
)


def width_fill() -> Suite:
    """``*`` fill placement, overflow of fixed formats, text never overflowing, at four widths.

    Output is mostly digits so that character and pixel widths agree (ARCHITECTURE.md section
    8); the few formats with letters or slashes test the overflow kind, not the fit threshold.
    """
    cases = tuple(
        Case("width_fill", tag, value, fmt) for fmt in _FILL_FORMATS for tag, value in _FILL_VALUES
    )
    return Suite("width_fill", cases, widths=(None, *_FILL_WIDTHS))


def numeric_core_width() -> Suite:
    """Every numeric_core case at three column widths, read with ``string value``."""
    base = numeric_core()
    cases = tuple(Case("numeric_core_width", c.tag, c.value, c.format) for c in base.cases)
    return Suite("numeric_core_width", cases, widths=(6, 10, 14))


_TEXT_OVERFLOW_FORMATS: tuple[str, ...] = ('@" units"', "_(@_)", '"["@"]"', "@@", "@", '"<"@">"')


def text_overflow() -> Suite:
    """Does text through a section with literals or pads (no fill) ever overflow to '#'?"""
    cases = tuple(
        Case("text_overflow", tag, value, fmt)
        for fmt in _TEXT_OVERFLOW_FORMATS
        for tag, value in (("short", "ab"), ("long", "Hello World"))
    )
    return Suite("text_overflow", cases, widths=(None, 3, 8, 15))


_MONTHS = (
    "January", "February", "March", "April", "May", "June", "July", "August", "September",
    "October", "November", "December",
)  # fmt: skip
_DAYS = ("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")
_MIXED = (
    "Hello World",
    "1,234.50",
    "-12345678",
    "1.23457E+11",
    "12/31/2023",
    "$1,234.00",
    "(1,234)",
    "TRUE",
    "hello world text",
    "Tuesday, January 4, 2000",
    "Sunday, December 3, 2000",
    "1234.50---",
)


def _measure_strings() -> list[str]:
    out: list[str] = []
    for code in range(32, 127):
        out.extend(chr(code) * n for n in (1, 2, 5, 10))
    out += [f"{a}{b}" for a in "0123456789" for b in "0123456789"]
    out += [*_MONTHS, *(m[:3] for m in _MONTHS), *_DAYS, *(d[:3] for d in _DAYS)]
    out += ["AM", "PM", "E+07", "####", *_MIXED]
    return list(dict.fromkeys(out))


def _measure(name: str, font_size: int | None) -> Suite:
    cases = tuple(Case(name, f"s{i}", text, "@") for i, text in enumerate(_measure_strings()))
    return Suite(name, cases, widths=(), measure=True, font_size=font_size)


_SPACE_FILL_FORMATS: tuple[str, ...] = (
    '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)',
    "0* ",
    "* 0",
)
_SPACE_FILL_VALUES: tuple[tuple[str, object], ...] = (
    ("zero", 0),
    ("one", 1),
    ("neg-one", -1),
    ("twelve", 12),
    ("1234.5", 1234.5),
    ("neg-1234.5", -1234.5),
    ("half", 0.5),
    ("million", 1234567.891),
    ("text", "abc"),
    ("bool", True),
)


def _space_fill(name: str, font_size: int) -> Suite:
    """Fills of spaces at several widths in a workbook of the given Normal font size.

    Autofit cannot resolve the space's advance (CAPTURING.md section 2 item 24); the count of fill
    spaces around a known text in a known budget can, so each measured size gets one of these.
    """
    cases = tuple(
        Case(name, tag, value, fmt)
        for fmt in _SPACE_FILL_FORMATS
        for tag, value in _SPACE_FILL_VALUES
    )
    return Suite(name, cases, widths=(None, 6, 10, 14, 20), font_size=font_size)


def space_fill9() -> Suite:
    """Space fills at Calibri 9."""
    return _space_fill("space_fill9", 9)


def space_fill10() -> Suite:
    """Space fills at Calibri 10."""
    return _space_fill("space_fill10", 10)


def space_fill11() -> Suite:
    """Space fills at Calibri 11 (openpyxl's default workbook font)."""
    return _space_fill("space_fill11", 11)


def space_fill12() -> Suite:
    """Space fills at Calibri 12 (Excel for Mac's default)."""
    return _space_fill("space_fill12", 12)


def space_fill14() -> Suite:
    """Space fills at Calibri 14."""
    return _space_fill("space_fill14", 14)


def space_fill16() -> Suite:
    """Space fills at Calibri 16."""
    return _space_fill("space_fill16", 16)


def measure9() -> Suite:
    """Autofit widths of the measure texts in a Calibri 9 workbook."""
    return _measure("measure9", 9)


def measure10() -> Suite:
    """Autofit widths of the measure texts in a Calibri 10 workbook."""
    return _measure("measure10", 10)


def measure14() -> Suite:
    """Autofit widths of the measure texts in a Calibri 14 workbook."""
    return _measure("measure14", 14)


def measure16() -> Suite:
    """Autofit widths of the measure texts in a Calibri 16 workbook."""
    return _measure("measure16", 16)


def measure11() -> Suite:
    """Autofit widths (units and points) of about 540 texts in a Calibri 11 workbook."""
    return _measure("measure11", None)


def measure12() -> Suite:
    """The same texts in a workbook whose Normal style is Calibri 12 (Excel for Mac's default)."""
    return _measure("measure12", 12)


# Column model. Widths written into the file, columns without <col>, columns narrower than
# one unit, and the 255-character limit (CAPTURING.md section 2 item 28).

_FILE_WIDTHS: tuple[float | None, ...] = (
    None,
    *(k / 8 for k in range(4, 97)),  # 0.5 to 12 in eighths
    3.7109375, 8.43, 8.7109375, 9.140625, 10.7109375, 13, 15, 20, 30, 60, 100, 255,
    # MDW * width just past a half, for each MDW from 5 to 8: separates the ECMA-376 pixel
    # formula (rounds up from 1 - trunc(128 / MDW) / 256 * MDW, about .508 at 6) from half-down
    *(round((k + f) / mdw, 7) for mdw in (5, 6, 7, 8) for k in (20, 50)
      for f in (0.502, 0.504, 0.506, 0.51)),
)  # fmt: skip


def _column_cases(name: str) -> tuple[Case, ...]:
    """Digit runs, two fills and two General values: enough to read a column's text budget."""
    cases = [Case(name, f"digits{n}", int("8" * n), "0") for n in range(1, 16)]
    cases += [
        Case(name, "fill-dash", 1, "0*-"),
        Case(name, "fill-space", 1, "* 0"),
        Case(name, "general-7.3", 1234567.891, "General"),
        Case(name, "general-0.9", 0.123456789, "General"),
    ]
    return tuple(cases)


def _column_file(
    name: str,
    font_size: int | None,
    font_name: str = "Calibri",
    sheet_format: tuple[tuple[str, float], ...] = (),
    widths: tuple[float | None, ...] = _FILE_WIDTHS,
) -> Suite:
    return Suite(
        name,
        _column_cases(name),
        widths=widths,
        font_size=font_size,
        font_name=font_name,
        width_source="file",
        sheet_format=sheet_format,
    )


def column_file9() -> Suite:
    """``<col width>`` as openpyxl writes it, read back as dialog units and points, Calibri 9."""
    return _column_file("column_file9", 9)


def column_file10() -> Suite:
    """The same at Calibri 10."""
    return _column_file("column_file10", 10)


def column_file11() -> Suite:
    """The same in openpyxl's default workbook (Calibri 11)."""
    return _column_file("column_file11", None)


def column_file12() -> Suite:
    """The same at Calibri 12."""
    return _column_file("column_file12", 12)


def column_file14() -> Suite:
    """The same at Calibri 14."""
    return _column_file("column_file14", 14)


def column_file16() -> Suite:
    """The same at Calibri 16."""
    return _column_file("column_file16", 16)


_DEFAULT_WIDTHS: tuple[float | None, ...] = (None, 8, 8.43, 10)


def column_default_base10_11() -> Suite:
    """A column without ``<col>`` when ``baseColWidth`` is 10 (Calibri 11)."""
    return _column_file("column_default_base10_11", None, sheet_format=(("baseColWidth", 10),),
                        widths=_DEFAULT_WIDTHS)  # fmt: skip


def column_default_base10_14() -> Suite:
    """A column without ``<col>`` when ``baseColWidth`` is 10 (Calibri 14)."""
    return _column_file("column_default_base10_14", 14, sheet_format=(("baseColWidth", 10),),
                        widths=_DEFAULT_WIDTHS)  # fmt: skip


def column_default_dcw12_11() -> Suite:
    """A column without ``<col>`` when ``defaultColWidth`` is 12 (Calibri 11)."""
    return _column_file("column_default_dcw12_11", None, sheet_format=(("defaultColWidth", 12),),
                        widths=_DEFAULT_WIDTHS)  # fmt: skip


def column_default_dcw843_14() -> Suite:
    """A column without ``<col>`` when ``defaultColWidth`` is 8.43 (Calibri 14)."""
    return _column_file("column_default_dcw843_14", 14,
                        sheet_format=(("defaultColWidth", 8.43),),
                        widths=_DEFAULT_WIDTHS)  # fmt: skip


_NARROW_CASES: tuple[tuple[str, object, str], ...] = (
    ("digit", 8, "0"),
    ("digits2", 88, "0"),
    ("general-1", 1, "General"),
    ("general-12", 12, "General"),
    ("general-half", 0.5, "General"),
    ("general-neg", -1, "General"),
    ("general-big", 123456, "General"),
    ("fixed", 1.5, "0.0"),
    ("fill", 1, "0*-"),
    ("date", 36529, "m/d/yy"),
    ("bool", True, "General"),
    ("text", "abc", "General"),
    ("text-at", "abc", "@"),
    ("text-fill", "abc", "@*-"),
    ("literal", 1, '"x"'),
    ("empty-section", 1, ";;;"),
)


def _column_narrow(name: str, font_size: int | None, mdw: int) -> Suite:
    """Dialog widths below one unit and just above, set by the script: every point to MDW + 7."""
    widths = tuple(round(p / (mdw + 5), 2) for p in range(1, mdw + 6)) + tuple(
        round((p - 5) / mdw, 2) for p in range(mdw + 6, mdw + 13)
    )
    cases = tuple(Case(name, tag, value, fmt) for tag, value, fmt in _NARROW_CASES)
    return Suite(name, cases, widths=(None, *widths), font_size=font_size)


def column_narrow11() -> Suite:
    """Columns narrower than one unit, Calibri 11."""
    return _column_narrow("column_narrow11", None, 6)


def column_narrow14() -> Suite:
    """Columns narrower than one unit, Calibri 14."""
    return _column_narrow("column_narrow14", 14, 7)


_LIMIT_FORMATS: tuple[str, ...] = ("0*-", "* 0", "0.00*-", "@*-", "*-@", '"x"*.0', "0")
_LIMIT_VALUES: tuple[tuple[str, object], ...] = (
    ("one", 1),
    ("long", 123456789012345),
    ("huge", 1e300),
    ("text", "abc"),
)


def limits() -> Suite:
    """Fills and ``#`` runs near 255 characters, in wide columns (Calibri 11)."""
    widths: tuple[float | None, ...] = (None, 40, 60, 80, 82, 84, 86, 88, 90, 100, 120, 125,
                                        127, 128, 130, 150, 200, 254, 255)  # fmt: skip
    cases = tuple(
        Case("limits", tag, value, fmt) for fmt in _LIMIT_FORMATS for tag, value in _LIMIT_VALUES
    )
    return Suite("limits", cases, widths=widths)


# General at whole-point widths. The width_general suites use whole dialog widths (and
# 8.43, which is 8.5); columns read from files are mostly fractional (openpyxl's 8.43 is 7.67
# units at Calibri 11), so these read the General budget at every point.


def _general_points(
    name: str, font_size: int | None, mdw: int, font_name: str = "Calibri"
) -> Suite:
    widths = tuple(round((p - 5) / mdw, 2) for p in range(mdw + 5, 101))
    cases = tuple(Case(name, c.tag, c.value, c.format) for c in width_general().cases)
    return Suite(name, cases, widths=(None, *widths), font_size=font_size, font_name=font_name)


def general_points9() -> Suite:
    """The ``width_general`` values at every whole-point column up to 100 points, Calibri 9."""
    return _general_points("general_points9", 9, 5)


def general_points11() -> Suite:
    """The same at Calibri 11."""
    return _general_points("general_points11", None, 6)


def general_points12() -> Suite:
    """The same at Calibri 12."""
    return _general_points("general_points12", 12, 6)


def general_points14() -> Suite:
    """The same at Calibri 14."""
    return _general_points("general_points14", 14, 7)


def general_points16() -> Suite:
    """The same at Calibri 16."""
    return _general_points("general_points16", 16, 8)


_GENERAL_LITERAL_FORMATS: tuple[str, ...] = ('General"x"', "( General )", '"$"General',
                                             'General" units"', "General;-General")  # fmt: skip


def general_literals_points() -> Suite:
    """General among literals at every whole-point column up to 100 points (Calibri 11)."""
    name = "general_literals_points"
    widths = tuple(round((p - 5) / 6, 2) for p in range(11, 101))
    cases = tuple(
        Case(name, c.tag, c.value, fmt)
        for fmt in _GENERAL_LITERAL_FORMATS
        for c in width_general().cases
    )
    return Suite(name, cases, widths=(None, *widths))


# Cells whose font differs from the workbook's Normal style (CAPTURING.md section 2 item
# 29). The tag ends in the cell font's label in brackets, "[normal]" for the Normal style; the
# capture test reads the cell font from it.

_CELL_FONT_VALUES: tuple[tuple[str, object, str], ...] = (
    *((f"digits{n}", int("8" * n), "0") for n in range(3, 15)),
    ("fill-dash", 1, "0*-"),
    ("fill-space", 1, "* 0"),
    ("text-fill", "ab", "@*-"),
    ("general-7.3", 1234567.891, "General"),
    ("general-neg8", -12345678, "General"),
    ("general-small", 0.000123, "General"),
    ("general-12", 123456789012, "General"),
    ("comma", 1234567.891, "#,##0.00"),
    ("date-long", 36529, "dddd, mmmm d, yyyy"),
    ("letters", 1, '0" Wmwmwm"'),
)


def _cell_font_cases(
    name: str, fonts: tuple[CellFont | None, ...], values: tuple[tuple[str, object, str], ...]
) -> tuple[Case, ...]:
    return tuple(
        Case(name, f"{tag} [{font.label if font else 'normal'}]", value, fmt, font=font)
        for font in fonts
        for tag, value, fmt in values
    )


def _points(mdw: int, low: int = 11, high: int = 100) -> tuple[float, ...]:
    """Dialog widths at every whole point from ``low`` to ``high`` for a Normal font of MDW."""
    return tuple(round((p - 5) / mdw, 2) for p in range(max(low, mdw + 5), high + 1))


_REGULAR_CELL_FONTS: tuple[CellFont | None, ...] = (
    None,
    *(CellFont("Calibri", s) for s in (9, 10, 12, 14, 16)),
)


def cell_font() -> Suite:
    """Calibri 9 to 16 cells in a Calibri 11 workbook: fit, fills, General, dates, literals."""
    cases = _cell_font_cases("cell_font", _REGULAR_CELL_FONTS, _CELL_FONT_VALUES)
    return Suite("cell_font", cases, widths=(None, *_points(6)))


def _general_values() -> tuple[tuple[str, object, str], ...]:
    return tuple((c.tag, c.value, c.format) for c in width_general().cases)


def general_cell_font() -> Suite:
    """The ``width_general`` values in Calibri 9 to 16 cells of a Calibri 11 workbook."""
    fonts = tuple(CellFont("Calibri", s) for s in (9, 10, 12, 14, 16))
    cases = _cell_font_cases("general_cell_font", fonts, _general_values())
    return Suite("general_cell_font", cases, widths=(None, *_points(6)))


def cell_font_numeric() -> Suite:
    """Every ``numeric_core`` case in Calibri 9 and 14 cells of a Calibri 11 workbook."""
    values = tuple((c.tag, c.value, c.format) for c in numeric_core().cases)
    fonts = (CellFont("Calibri", 9), CellFont("Calibri", 14))
    cases = _cell_font_cases("cell_font_numeric", fonts, values)
    return Suite("cell_font_numeric", cases, widths=(6, 10, 14))


_ZERO_SIGN_FORMATS: tuple[str, ...] = ("General", "[Red]General", "@", "[>100]0.00",
                                       "General;General", "[Blue]General;[Red]General",
                                       '@" x"', "")  # fmt: skip
_ZERO_SIGN_VALUES: tuple[tuple[str, object], ...] = (
    ("neg-0.05", -0.05),
    ("neg-0.001", -0.001),
    ("neg-1.5e-07", -1.5e-07),
    ("neg-0.4", -0.4),
    ("neg-1.5", -1.5),
)


def general_zero_sign() -> Suite:
    """Negatives that General reduces to zero, under the plain format and General sections."""
    name = "general_zero_sign"
    cases = tuple(
        Case(name, tag, value, fmt)
        for fmt in _ZERO_SIGN_FORMATS
        for tag, value in _ZERO_SIGN_VALUES
    )
    return Suite(name, cases, widths=(None, *_points(6, 11, 50)))


# Glyph tables per family, style and size (CAPTURING.md section 2 item 30). The Normal
# style is the regular face of the family at the size; the cells carry the style, so autofit and
# the fills measure the styled face against the regular column (item 29).

_FAMILIES: tuple[str, ...] = ("Calibri", "Aptos Narrow", "Arial")
_STYLES: tuple[tuple[bool, bool], ...] = (
    (False, False),
    (True, False),
    (False, True),
    (True, True),
)
_TABLE_SIZES: tuple[int, ...] = (9, 10, 11, 12, 14, 16, 18, 20, 24)
_NAMED_SIZES: tuple[int, ...] = (9, 10, 11, 12, 14, 16)  # regular Calibri: measure<size> suites


def _table_slug(family: str, bold: bool, italic: bool, size: int) -> str:
    style = "_".join(n for n, on in (("bold", bold), ("italic", italic)) if on)
    return family.lower().replace(" ", "_") + (f"_{style}" if style else "") + str(size)


def _styled(name: str, cases: tuple[Case, ...], font: CellFont | None) -> tuple[Case, ...]:
    """The cases with ``font`` on their cells and its label at the end of the tag."""
    if font is None:
        return cases
    return tuple(Case(name, f"{c.tag} [{font.label}]", c.value, c.format, font=font) for c in cases)


def _table_suites() -> dict[str, Callable[[], Suite]]:
    """``measure_<family>[_<style>]<size>`` and ``space_fill_...`` for every table but the six
    regular Calibri ones, which are ``measure<size>`` and ``space_fill<size>``."""
    out: dict[str, Callable[[], Suite]] = {}
    for family in _FAMILIES:
        for bold, italic in _STYLES:
            for size in _TABLE_SIZES:
                if family == "Calibri" and not (bold or italic) and size in _NAMED_SIZES:
                    continue
                slug = _table_slug(family, bold, italic, size)
                font = CellFont(family, size, bold, italic) if (bold or italic) else None

                def measure(slug: str = slug, font: CellFont | None = font, size: int = size,
                            family: str = family) -> Suite:  # fmt: skip
                    name = f"measure_{slug}"
                    base = _measure(name, size)
                    return Suite(name, _styled(name, base.cases, font), widths=(), measure=True,
                                 font_size=size, font_name=family)  # fmt: skip

                def space_fill(slug: str = slug, font: CellFont | None = font, size: int = size,
                               family: str = family) -> Suite:  # fmt: skip
                    name = f"space_fill_{slug}"
                    base = _space_fill(name, size)
                    return Suite(name, _styled(name, base.cases, font), widths=base.widths,
                                 font_size=size, font_name=family)  # fmt: skip

                out[f"measure_{slug}"] = measure
                out[f"space_fill_{slug}"] = space_fill
    return out


_STYLED_CELL_FONTS: tuple[CellFont | None, ...] = (
    CellFont("Calibri", 11, bold=True),
    CellFont("Calibri", 11, italic=True),
    CellFont("Calibri", 11, bold=True, italic=True),
    CellFont("Calibri", 14, bold=True),
    CellFont("Aptos Narrow", 11),
    CellFont("Aptos Narrow", 11, bold=True),
    CellFont("Aptos Narrow", 14, italic=True),
)


def cell_font_styles() -> Suite:
    """Bold, italic and Aptos Narrow cells in a Calibri 11 workbook, at every point."""
    cases = _cell_font_cases("cell_font_styles", _STYLED_CELL_FONTS, _CELL_FONT_VALUES)
    return Suite("cell_font_styles", cases, widths=(None, *_points(6)))


def general_cell_font_styles() -> Suite:
    """The ``width_general`` values in bold and Aptos Narrow cells of a Calibri 11 workbook."""
    fonts = (CellFont("Calibri", 11, bold=True), CellFont("Aptos Narrow", 11),
             CellFont("Aptos Narrow", 16, bold=True))  # fmt: skip
    cases = _cell_font_cases("general_cell_font_styles", fonts, _general_values())
    return Suite("general_cell_font_styles", cases, widths=(None, *_points(6)))


def column_file_aptos_narrow11() -> Suite:
    """The file widths in a workbook whose Normal style is Aptos Narrow 11."""
    return _column_file("column_file_aptos_narrow11", 11, font_name="Aptos Narrow")


def general_points_aptos_narrow11() -> Suite:
    """The ``width_general`` values at every point, Normal style Aptos Narrow 11."""
    s = _general_points("general_points_aptos_narrow11", 11, 6)
    return Suite(s.name, s.cases, widths=s.widths, font_size=11, font_name="Aptos Narrow")


def numeric_core_width_aptos_narrow11() -> Suite:
    """Every ``numeric_core`` case at widths 6, 10 and 14, Normal style Aptos Narrow 11."""
    name = "numeric_core_width_aptos_narrow11"
    cases = tuple(Case(name, c.tag, c.value, c.format) for c in numeric_core().cases)
    return Suite(name, cases, widths=(6, 10, 14), font_size=11, font_name="Aptos Narrow")


_ARIAL_CELL_FONTS: tuple[CellFont | None, ...] = (
    CellFont("Arial", 10),
    CellFont("Arial", 11),
    CellFont("Arial", 14),
    CellFont("Arial", 10, bold=True),
    CellFont("Arial", 11, bold=True),
    CellFont("Arial", 11, italic=True),
)


def cell_font_arial() -> Suite:
    """Arial cells in a Calibri 11 workbook, at every point: fit, fills, General, dates."""
    cases = _cell_font_cases("cell_font_arial", _ARIAL_CELL_FONTS, _CELL_FONT_VALUES)
    return Suite("cell_font_arial", cases, widths=(None, *_points(6)))


def general_cell_font_arial() -> Suite:
    """The ``width_general`` values in Arial 10, 11 and bold 11 cells of a Calibri 11 workbook."""
    fonts = (CellFont("Arial", 10), CellFont("Arial", 11), CellFont("Arial", 11, bold=True))
    cases = _cell_font_cases("general_cell_font_arial", fonts, _general_values())
    return Suite("general_cell_font_arial", cases, widths=(None, *_points(6)))


_LARGE_CELL_FONTS: tuple[CellFont | None, ...] = (
    None,
    *(CellFont("Calibri", s) for s in (16, 18, 20, 24)),
    *(CellFont("Aptos Narrow", s) for s in (18, 20, 24)),
    *(CellFont("Arial", s) for s in (14, 16, 18, 20, 24)),
)


def cell_font_large() -> Suite:
    """Cell fonts whose digit is past 8 points in a Calibri 11 workbook, at every point.

    A digit width of 9 or more gives a padding of 7 points or more, against the Normal font's 5:
    the suite decides whether the cell loses the difference. Calibri 16 and Arial 14 (digit 8,
    padding 5) are controls.
    """
    cases = _cell_font_cases("cell_font_large", _LARGE_CELL_FONTS, _CELL_FONT_VALUES)
    return Suite("cell_font_large", cases, widths=(None, *_points(6)))


# Normal fonts and their digit widths (points) for the half-point probe: odd digits land a column
# on a half point at widths k + 0.5, digits 6 and 10 at k + 0.25 and k + 0.75
_HALF_POINT_FONTS: tuple[tuple[str, int, int], ...] = (
    ("Calibri", 9, 5), ("Calibri", 11, 6), ("Calibri", 14, 7), ("Calibri", 18, 9),
    ("Calibri", 20, 10), ("Arial", 16, 9), ("Arial", 20, 11), ("Arial", 24, 13),
)  # fmt: skip


def _half_points(family: str, size: int, mdw: int) -> Suite:
    """Widths from 1 to 20 whose column ``MDW * w + P`` is a half point, Normal font as named."""
    pad = 2 * math.ceil(mdw / 4) + 1
    widths = tuple(k / 4 for k in range(4, 81) if (mdw * k / 4 + pad) % 1 == 0.5)
    slug = family.lower().replace(" ", "_")
    name = f"column_half_points_{slug}{size}"
    cases = tuple(Case(name, tag, value, fmt) for tag, value, fmt in _CELL_FONT_VALUES)
    return Suite(name, cases, widths=widths, font_size=size, font_name=family)


def numeric_core_width_arial10() -> Suite:
    """Every ``numeric_core`` case at widths 6, 10 and 14, Normal style Arial 10."""
    name = "numeric_core_width_arial10"
    cases = tuple(Case(name, c.tag, c.value, c.format) for c in numeric_core().cases)
    return Suite(name, cases, widths=(6, 10, 14), font_size=10, font_name="Arial")


# Error values (CAPTURING.md section 2 item 32). Formulas produce the seven classic codes;
# the value is a CellError, written to the TSV with value_type "error".

_ERROR_FORMULAS: tuple[tuple[str, str], ...] = (
    ("#DIV/0!", "=1/0"),
    ("#N/A", "=NA()"),
    ("#NUM!", "=SQRT(-1)"),
    ("#VALUE!", '="a"+1'),
    ("#NAME?", "=XYZZY()"),
    ("#REF!", "=#REF!"),
    ("#NULL!", "=SUM(A1:A2 B1:B2)"),
)
_ERROR_FORMATS: tuple[str, ...] = ("General", "0", "@", "[Red]0", ";;;", "0;-0;0;@", '"x"0',
                                   "0.00*-", "[Blue]General")  # fmt: skip


def error_width() -> Suite:
    """Every classic error under nine formats at widths 1 to 12, in Calibri 11 and 14 cells."""
    name = "error_width"
    cases = tuple(
        Case(
            name,
            f"{code} [{font.label if font else 'normal'}]",
            CellError(code),
            fmt,
            formula=formula,
            font=font,
        )
        for font in (None, CellFont("Calibri", 14))
        for fmt in _ERROR_FORMATS
        for code, formula in _ERROR_FORMULAS
    )
    return Suite(name, cases, widths=(None, *range(1, 13)), colors=True)


# General with a three-digit exponent. The width_general values with one are round (1e100,
# 1.5e300), so they never show whether the mantissa gives way to the longer exponent. The
# two-digit rows beside them are controls, the carries cross from two digits to three.

_EXPONENT_VALUES: tuple[tuple[str, float], ...] = (
    ("dbl-min", 2.2250738585072014e-308),
    ("dbl-max", 1.7976931348623157e308),
    ("subnormal-1e-310", 1e-310),
    ("subnormal-min", 5e-324),
    ("tiny-1e-300", 1e-300),
    ("tiny-long", 1.23456789e-300),
    ("tiny-1.2345e-200", 1.2345e-200),
    ("tiny-1.23456e-200", 1.23456e-200),
    ("tiny-1.23445e-200", 1.23445e-200),
    ("tiny-1.5e-100", 1.5e-100),
    ("tiny-9.9995e-101", 9.9995e-101),
    ("tiny-9.99995e-101", 9.99995e-101),
    ("tiny-control-e-99", 1.23456789e-99),
    ("tiny-carry-to-e-99", 9.99995e-100),
    ("huge-1e100", 1e100),
    ("huge-long", 1.23456789e100),
    ("huge-1.2345e200", 1.2345e200),
    ("huge-1.23456e200", 1.23456e200),
    ("huge-1.23445e200", 1.23445e200),
    ("huge-9.9995e100", 9.9995e100),
    ("huge-9.99995e100", 9.99995e100),
    ("huge-control-e99", 1.23456789e99),
    ("huge-carry-to-e100", 9.99995e99),
    ("huge-carry-short-e99", 9.9999e99),
    ("neg-dbl-min", -2.2250738585072014e-308),
    ("neg-dbl-max", -1.7976931348623157e308),
    ("neg-long", -1.23456789e100),
    ("neg-control-e99", -1.23456789e99),
    ("neg-tiny-e-20", -1.23456789e-20),
    ("neg-tiny-1e-20", -1e-20),
    ("neg-tiny-e-99", -1.23456789e-99),
)


def general_exponent3() -> Suite:
    """General, bare and in other forms, with three-digit exponents at every point to 100."""
    name = "general_exponent3"
    formats = ("General", "[Red]General", 'General"x"', "( General )", "General;-General", "@")
    cases = tuple(Case(name, tag, value, f) for f in formats for tag, value in _EXPONENT_VALUES)
    widths = tuple(round((p - 5) / 6, 2) for p in range(11, 101))
    return Suite(name, cases, widths=(None, *widths))


def general_exponent_sweep() -> Suite:
    """Where the mantissa gives way: long mantissas at exponents from 5 to 308, either sign."""
    name = "general_exponent_sweep"
    powers = (*range(11, 21), 50, *range(90, 111), 200, 300, 307)
    small = (5, 9, 10, 20, 50, *range(90, 111), 200, 300, 307)
    cases = []
    for mantissa in ("1", "1.23456789", "9.87654321", "9.99995", "9.999995"):
        exponents = [f"e+{e}" for e in powers] + [f"e-{e}" for e in small]
        for e in exponents:
            value = float(mantissa + e)
            cases.extend(Case(name, f"{mantissa}{e}", value, f) for f in ("General", 'General"x"'))
    widths = tuple(round((p - 5) / 6, 2) for p in range(11, 91))
    return Suite(name, tuple(cases), widths=(None, *widths))


def subnormal() -> Suite:
    """Doubles below the smallest normal one, and their neighbors, under several formats."""
    name = "subnormal"
    values = (
        ("dbl-min", 2.2250738585072014e-308),
        ("dbl-min-next", 2.225073858507202e-308),
        ("largest-subnormal", 2.225073858507201e-308),
        ("subnormal-1e-308", 1e-308),
        ("subnormal-1e-310", 1e-310),
        ("subnormal-min", 5e-324),
        ("neg-dbl-min", -2.2250738585072014e-308),
        ("neg-largest-subnormal", -2.225073858507201e-308),
        ("neg-subnormal-1e-310", -1e-310),
    )
    formats = (
        "General",
        "0",
        "0.00E+00",
        "0.0E+000",
        '0;"neg";"zero"',
        "[>0]0;[<0]-0;0",
        "m/d/yy",
        "# ?/?",
    )
    cases = tuple(Case(name, tag, value, f) for f in formats for tag, value in values)
    return Suite(name, cases)


# Every letter of either case, alone, doubled, after 0 and after a date code, and the forms of
# the Buddhist-year code; the refused ones are unit tests (capture/letters.py).

_LETTER_VALUES: tuple[tuple[str, object], ...] = (
    ("num-1234.5678", 1234.5678),
    ("neg-0.5", -0.5),
    ("zero", 0),
    ("serial-12.5", 12.5),
    ("serial-45000.75", 45000.75),
    ("frac-0.25", 0.25),
    ("text", "abc"),
    ("bool", True),
)


def _letter_suite(name: str, formats: tuple[str, ...]) -> Suite:
    cases = tuple(Case(name, tag, value, f) for f in formats for tag, value in _LETTER_VALUES)
    return Suite(name, cases, widths=(None, 6, 12))


def letters() -> Suite:
    """Lower-case letters and the Buddhist-year forms (``capture/letters.py``) Excel renders."""
    from capture.letters import accepted

    formats = accepted()
    upper = ascii_uppercase_forms(formats)
    return _letter_suite("letters", tuple(f for f in formats if f not in upper))


def letters_upper() -> Suite:
    """Upper-case letters: a workbook holding 259 custom formats is refused, half of them not."""
    from capture.letters import accepted

    return _letter_suite("letters_upper", ascii_uppercase_forms(accepted()))


def ascii_uppercase_forms(formats: tuple[str, ...]) -> tuple[str, ...]:
    """The sweep's forms of an upper-case letter: ``X``, ``XX``, ``0X``, ``yyyy X``."""
    forms = {
        form
        for letter in ascii_uppercase
        for form in (letter, letter * 2, f"0{letter}", f"yyyy {letter}")
    }
    return tuple(f for f in formats if f in forms)


def letters1904() -> Suite:
    """The year codes under the 1904 date system."""
    name = "letters1904"
    formats = ("b", "bb", "bbb", "bbbb", "abc", "b/m/d", "g", "e", "b1bbbb", "[$-409]bbbb")
    values = (("zero", 0), ("one", 1), ("neg", -1), ("serial", 44927.5))
    cases = tuple(
        Case(name, tag, value, f, date1904=True) for f in formats for tag, value in values
    )
    return Suite(name, cases, widths=(None, 12), date1904=True)


def huge_values() -> Suite:
    """Fraction and elapsed formats with values too large for their arithmetic."""
    name = "huge_values"
    formats = (
        "# ?/?",
        "# ?/10",
        "# ??/16",
        "# 0/0",
        "?/?",
        "?/?%",
        "?/2",
        "?/10",
        "?/16",
        "?/100",
        "0/10",
        "# ?/?%",
        "?/10%",
        "# ??/16%",
        "[h]",
        "[hh]",
        "[m]",
        "[s]",
        "[ss]",
        "[h]:mm:ss",
    )
    values = (
        ("1e15", 1e15),
        ("1e16", 1e16),
        ("1e100", 1e100),
        ("1e300", 1e300),
        ("1e303", 1e303),
        ("1e304", 1e304),
        ("dbl-max", 1.7976931348623157e308),
        ("neg-1e300", -1e300),
        ("neg-dbl-max", -1.7976931348623157e308),
    )
    cases = tuple(Case(name, tag, value, f) for f in formats for tag, value in values)
    return Suite(name, cases, widths=(None, 12))


def empty_text() -> Suite:
    """A cell holding the empty text (``=""``), which openpyxl cannot write as a constant."""
    name = "empty_text"
    formats = (
        "General",
        "@",
        '@" units"',
        '"<"@">"',
        "(@)",
        "_(@_)",
        "@*-",
        "*-@",
        "c@",
        "0",
        "0;0;0",
        '"pos";"neg";"zero";"text"',
        "0;0;0;@",
        '0;0;0;"x"@',
        ";;;",
        "[Red]@",
        '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)',
        "m/d/yy",
        "[Red]General",
    )
    cases = tuple(Case(name, 'formula:=""', "", f, formula='=""') for f in formats)
    return Suite(name, cases, widths=(None, 6, 12))


def fraction_percent() -> Suite:
    """Fractions with percent: where a large numerator stops showing."""
    name = "fraction_percent"
    formats = (
        "?/10%",
        "??/10%",
        "???/10%",
        "?/100%",
        "?/2%",
        "??/16%",
        "# ?/10%",
        "?/?%",
        "0/10%",
        "?/10",
        "?/100",
        "?/16",
        "0/10",
        "?/2",
        "?/?",
    )
    values = tuple(
        (repr(v), v)
        for v in (
            1,
            2,
            5,
            9,
            10,
            20,
            32.767,
            32.768,
            50,
            60,
            100,
            327.67,
            327.68,
            1000,
            3276.7,
            3276.8,
            16383.5,
            16384,
            21474,
            32767,
            32768,
            44927.75,
            65535,
            65536,
            214748364.7,
            214748364.8,
            2147483647,
            2147483648,
            -1,
            -60,
            -32768,
            0.5,
        )
    )
    cases = tuple(Case(name, tag, value, f) for f in formats for tag, value in values)
    return Suite(name, cases, widths=(None, 12))


def _merged(name: str, font_size: int | None) -> Suite:
    """Cells merged across columns: wide blocks, narrow blocks, mixed, with a zero-width column."""
    from xlformat import Font, file_column_metrics

    normal = Font("Calibri", float(font_size or 11))
    blocks = (
        (1, 1),
        (1, 2),
        (2, 2),
        (2, 5),
        (3, 3),
        (4, 4),
        (5, 5),
        (8.43, 8.43),
        (10, 10),
        (1, 1, 1),
        (2, 2, 2),
        (3, 4, 5),
        (8, 8, 8),
        (1, 1, 1, 1, 1),
        (0.5, 0.5),
        (0.3, 0.3),
        (0.2, 0.2, 0.2),
        (0.1, 0.1),
        (0.1, 0.1, 0.1, 0.1),
        (0.5, 3),
        (3, 0.5),
        (0.8, 0.8),
        (20, 0.5, 0.5),
        (0, 5),
        (5, 0),
        (0.18,),
        (0.3,),
        (0.5,),
        (0.65,),
        (0.8,),
        (1,),
        (1.2,),
        (2,),
    )
    formats = (
        "0",
        "#,##0.00",
        "m/d/yyyy",
        "dddd, mmmm d, yyyy",
        "General",
        "0* ",
        "*-0",
        "@",
        "@*-",
        '"x"0',
    )
    values: tuple[tuple[str, object], ...] = (
        ("short", 5),
        ("eight", 12345678),
        ("long", 1234567890123),
        ("dec", 1234.5678),
        ("neg", -1234.5678),
        ("serial", 44927.75),
        ("tiny", 1.5e-07),
        ("text", "abc"),
        ("bool", True),
    )
    cases = tuple(Case(name, f"merged:{tag}", value, f) for f in formats for tag, value in values)
    widths = tuple(
        sum(file_column_metrics(w, normal_font=normal, platform="mac").points for w in b)
        for b in blocks
    )
    return Suite(
        name,
        cases,
        widths=widths,
        font_size=font_size,
        width_source="file",
        merged=blocks,
    )


def merged11() -> Suite:
    """Merged cells at Calibri 11."""
    return _merged("merged11", None)


def merged14() -> Suite:
    """Merged cells at Calibri 14."""
    return _merged("merged14", 14)


def general_text_narrow() -> Suite:
    """A General that is not the General format, in columns from 1 to 30 points."""
    name = "general_text_narrow"
    formats = ("@", "@*-", "*-@", "_(@_)", '@" x"', "[Red]General", "General;General", "General")
    values = (
        ("pos-5", 5),
        ("pos-12", 12),
        ("pos-1234.5", 1234.5),
        ("pos-long", 12345678),
        ("pos-tiny", 1.5e-07),
        ("pos-half", 0.5),
        ("zero", 0),
        ("neg-1.5", -1.5),
        ("neg-9.5", -9.5),
        ("neg-10", -10),
        ("neg-12", -12),
        ("neg-1234.5", -1234.5),
        ("neg-long", -12345678),
        ("neg-tiny", -1.5e-07),
        ("neg-half", -0.5),
    )
    cases = tuple(Case(name, tag, value, f) for f in formats for tag, value in values)
    narrow = tuple(round(p / 11, 2) for p in range(1, 11))
    wide = tuple(round((p - 5) / 6, 2) for p in range(11, 31))
    return Suite(name, cases, widths=(*narrow, *wide))


def general_sign_narrow() -> Suite:
    """Negatives through a non-plain General with less than one character left beside the sign."""
    name = "general_sign_narrow"
    values = (
        -0.00001, -0.00009, -0.0001, -0.001, -0.004, -0.005, -0.01, -0.05, -0.09, -0.1, -0.2,
        -0.4, -0.49, -0.5, -0.51, -0.9, -0.99, -1, -1.1, -1.4, -1.49, -1.5, -1.51, -2, -2.5, -3,
        -3.5, -4, -4.4, -4.5, -5, -5.5, -8.5, -9, -9.4, -9.49, -9.5, -9.6, -9.9, -10, -10.5, -11,
        -12, -49.5, -50, -99, -99.4, -99.5, -100, -999, -999.5, -1000, -9999, -9999.5, -10000,
        -99999, -100000, -999999, -1000000, -1234567, -9999999, -10000000, -99999999, -100000000,
        -1e9, -1e10, -1e11, -1e12, -1e15, -1e21, -1e100,
    )  # fmt: skip
    cases = tuple(Case(name, repr(v), v, f) for f in ("@", "[Red]General") for v in values)
    return Suite(name, cases, widths=(1, 1.33, 1.5))


def _advance_tenths(name: str, font_size: int | None, mdw: int, glyphs: str) -> Suite:
    """Do fit and fill use a glyph's tenth of a point? Long runs at every point say."""
    runs = (1, 5, 9, 10, 11, 19, 20, 21, 30)
    formats = [f'"{glyph * n}"0' for glyph in glyphs for n in runs]
    formats += [f"*{glyph}0" for glyph in glyphs]
    formats += [f"0*{glyph}" for glyph in glyphs]
    cases = tuple(Case(name, "five", 5, f) for f in formats)
    every = tuple(round((p - 5) / mdw, 2) for p in range(mdw + 5, 400))
    far = tuple(round((p - 5) / mdw, 2) for p in range(400, 1500, 37))
    return Suite(name, cases, widths=(*every, *far), font_size=font_size, fast_cap=0)


def advance_tenths11() -> Suite:
    """The glyphs with a tenth at Calibri 11 (``W``, ``@``, ``M``, ``m``) and a whole one, ``H``."""
    return _advance_tenths("advance_tenths11", None, 6, "W@MmH")


def advance_tenths12() -> Suite:
    """The glyphs with a tenth at Calibri 12 (``W``, ``%``, ``w``) and a whole one, ``H``."""
    return _advance_tenths("advance_tenths12", 12, 6, "W%wH")


def elapsed_decimals() -> Suite:
    """A point and zeros after a date or time code: fractions of a second (``elapsed_forms``)."""
    from capture.elapsed_forms import ACCEPTED

    name = "elapsed_decimals"
    values: tuple[tuple[str, object], ...] = (
        ("zero", 0),
        ("half-second", 0.5 / 86400),
        ("second-and-a-half", 1.5 / 86400),
        ("near-minute", 59.9996 / 86400),
        ("rounds-up", 59.99996 / 86400),
        ("three-quarters", 0.75),
        ("one-and-a-half", 1.5),
        ("dec", 1234.5678),
        ("serial", 44927.75),
        ("neg-half", -0.5),
        ("neg-one", -1),
        ("text", "abc"),
        ("bool", True),
    )
    cases = tuple(Case(name, tag, value, f) for f in ACCEPTED for tag, value in values)
    return Suite(name, cases, widths=(None, 8, 30))


# TEXT(): the value and the format come from cells of sheet inputs, so no literal is rounded to
# 15 digits and no format is quoted; a format Excel refuses in a file only makes TEXT an error.

_TEXT_VALUES: tuple[tuple[str, object], ...] = (
    ("int", 1234),
    ("one", 1),
    ("zero", 0),
    ("neg-int", -1234),
    ("dec", 1234.5678),
    ("neg-dec", -1234.5678),
    ("half", 0.5),
    ("neg-half", -0.5),
    ("small", 0.001234),
    ("rounds-to-zero", -0.0004),
    ("hundredth", 0.015),
    ("million", 1234567.891),
    ("twelve-digits", 123456789012.0),
    ("sci-tiny", 1.5e-7),
    ("dbl-min", 2.2250738585072014e-308),
    ("sci-huge", 1.7976931348623157e308),
    ("huge-300", 1e300),
    ("serial", 44927.75),
    ("serial-frac", 0.75),
    ("serial-60", 60),
    ("serial-limit", 2958466),
    ("text", "abc"),
    ("text-spaces", " a b "),
    ("bool-true", True),
    ("bool-false", False),
    ("blank", None),
)

_TEXT_FORMULAS = (
    ("text-empty", "", '=""'),  # openpyxl writes an empty string as a blank cell
    ("error-div0", CellError("#DIV/0!"), "=1/0"),
    ("error-na", CellError("#N/A"), "=NA()"),
)

_TEXT_REFUSED = (
    "0.00e+00",
    "0;0;0;0;0",
    "[Red",
    '0.00"',
    "[Red][Blue]0",
    "[>1][<5]0",
    "@;@",
    "0;@;0",
    "yyyy 0",
    "0 yyyy",
    "0.00E+",
    "# ?/",
    "[hh]:mm:[ss]",
    "General General",
    "[Color57]0",
    "[]0",
    "[abc]0",
    "ss.0000",
    "yyyy @",
    "0 @",
    "# ?/?/?",
    "[>1]0;[>2]0;[>3]0",
    "0;0;0;[>1]@",
    "0.00e-00",
    "##0.0e+0",
    "0.00E+00;0.00e+00",
)


# suites captured after text_function, whose formats its workbook does not hold
_AFTER_TEXT_FUNCTION = (
    "language_tags",
    "language_calendars",
    "language_names",
    "language_cells",
    "language_forms",
    "text_codes",
    "text_letters",
    "decimal_holes",
    "german_formats",
    "german_autofit",
    "german_text",
    "narrow_space",
    "spanish_formats",
    "spanish_autofit",
    "spanish_text",
    "mexican_formats",
    "mexican_autofit",
    "mexican_text",
    "padding",
    "padding_aptos_narrow",
    "blanks",
    "blanks_aptos_narrow12",
    "blanks_arial10",
    "blanks_courier_new10",
    "blanks_verdana10",
    "blanks_georgia11",
    "line_feed_faces",
    "line_feed_faces_bold",
    "line_feed_faces_italic",
    "line_feed_faces_bold_italic",
    "carriage_return_faces",
    "carriage_return_faces_bold",
    "carriage_return_faces_italic",
    "carriage_return_faces_bold_italic",
    "tiny_cells",
    "tiny_normal_calibri",
    "tiny_normal_arial_narrow",
    "fill_breaks",
    "cell_font_small",
    "cell_font_under_arial12",
    "cell_font_under_calibri20",
    "small_cells",
    "small_normal_calibri6",
    "small_normal_arial7",
    "small_normal_verdana5",
)


def _text_formats() -> tuple[str, ...]:
    """Every format of the other suites, the empty one and those Excel refuses in a file."""
    from capture.elapsed_forms import REFUSED as ELAPSED_REFUSED
    from capture.letters import REFUSED

    formats = {"", '"#"', "\\#", '"###"', *_TEXT_REFUSED, *REFUSED, *ELAPSED_REFUSED}
    for path in sorted((ROOT / "tests" / "captures").iterdir()):
        name = path.name
        if (
            not name.endswith((".tsv", ".tsv.gz"))
            or ".measure." in name
            or ".layout." in name
            or name.startswith("text_function")
            or name.split(".")[0] in _AFTER_TEXT_FUNCTION
        ):
            continue
        formats.update(row.format_string for row in read_rows(path)[1])
    return tuple(sorted(formats))


def _text_cases(name: str, formats: Iterable[str], *, date1904: bool = False) -> tuple[Case, ...]:
    cases = []
    for f in formats:
        cases.extend(
            Case(name, f"text:{tag}", value, f, date1904=date1904, text_function=True)
            for tag, value in _TEXT_VALUES
        )
        cases.extend(
            Case(
                name,
                f"text:{tag}",
                value,
                f,
                date1904=date1904,
                formula=formula,
                text_function=True,
            )
            for tag, value, formula in _TEXT_FORMULAS
        )
    return tuple(cases)


def text_function() -> Suite:
    """``TEXT`` over every format of the other suites."""
    name = "text_function"
    return Suite(name, _text_cases(name, _text_formats()))


def text_function1904() -> Suite:
    """``TEXT`` in a 1904 workbook, under the formats of the ``date1904`` and year-code suites."""
    name = "text_function1904"
    formats = sorted(
        {
            row.format_string
            for suite in ("date1904", "letters1904")
            for row in read_rows(ROOT / "tests" / "captures" / f"{suite}.tsv")[1]
        }
    )
    return Suite(name, _text_cases(name, formats, date1904=True), date1904=True)


# --- fixed-denominator numerator (CAPTURING.md section 2 item 22) ---------------------------


def pin_formula(x: float) -> str:
    """A formula whose IEEE evaluation is exactly ``x``: ``(mh*2^27+ml)*2^e`` with mh, ml < 2^27.

    Every literal has at most 9 digits, so Excel's 15-digit literal parsing cannot alter it; the
    product and the sum are exact, and so is the scaling by a power of two.
    """
    assert x > 0
    assert math.isfinite(x)
    m, e = math.frexp(x)  # x = m * 2**e, 0.5 <= m < 1
    mant = int(m * 2**53)
    exp = e - 53
    assert math.ldexp(mant, exp) == x
    mh, ml = mant >> 27, mant & ((1 << 27) - 1)
    return f"=({mh}*2^27+{ml})*2^({exp})"


def _ulp_below(h: float) -> float:
    return math.ulp(math.nextafter(h, 0.0))


def _deficits(x: float, w: int, d: int, h: float) -> tuple[float, float]:
    """How many ulps (the spacing just below ``h``) the double product and the exact product of
    the fraction part sit below ``h``."""
    u = Fraction(_ulp_below(h))
    t_dbl = Fraction((x - w) * d)
    t_exact = (Fraction(x) - w) * d
    return float((Fraction(h) - t_dbl) / u), float((Fraction(h) - t_exact) / u)


def _deficit_ratio(j: float, h: float) -> float:
    """The half-step deficit relative to ``h``, in units of 2^-52."""
    return j * _ulp_below(h) / h / 2**-52


def _around_half(
    w: int, d: int, k: int, targets: Iterable[int], steps: int = 60
) -> list[tuple[str, float]]:
    """For each target j (ulps below h = k + 0.5 in the double product) the first double below
    W + h/D whose double fraction product sits exactly j ulps below h.

    The tag records D, W, k, j of the double product, the exact product's deficit and the ratio.
    """
    h = k + 0.5
    x = w + h / d
    found: dict[int, tuple[str, float]] = {}
    for _ in range(steps):
        if math.floor(x) == w:
            j_dbl, j_exact = _deficits(x, w, d, h)
            if j_dbl.is_integer() and int(j_dbl) in targets and int(j_dbl) not in found:
                r = _deficit_ratio(j_dbl, h)
                found[int(j_dbl)] = (f"D{d}-W{w}-k{k}-j{int(j_dbl)}-jx{j_exact:+.3f}-r{r:.4f}", x)
        x = math.nextafter(x, -math.inf)
    return [found[j] for j in sorted(found)]


_FIXED_FORMATS: dict[int, str] = {
    2: "# ?/2",
    3: "# ?/3",
    4: "# ?/4",
    7: "# ?/7",
    8: "# ?/8",
    10: "# ?/10",
    16: "# ??/16",
    32: "# ??/32",
    100: "# ??/100",
    1000: "# ???/1000",
}


def fraction_threshold() -> Suite:
    """Values a few ulps below a half step of a fixed denominator (CAPTURING.md §2 item 22).

    Every value is written twice: as ``repr`` text and as a formula that pins the double
    (``pin_formula``), so a disagreement would be the parser's, not the rule's. Groups:
    ``outlier`` (0.03125 less 1 to 6 fine ulps under ``# ??/16``), ``k0`` (h = 0.5, a binade
    boundary, for ten denominators, W = 0 and 1), ``sweep`` (D = 1000, k from 512 to 999, j = 2
    and 3, so that the relative deficit spans 1 to 2 x 2^-52), ``d16`` (every k of D = 16),
    ``d100`` (D = 100, k from 64 to 99) and ``w`` (the sweep at W = 1 and 12).
    """
    cases: list[Case] = []

    def add(group: str, tag: str, x: float, d: int) -> None:
        fmt = _FIXED_FORMATS[d]
        cases.append(Case("fraction_threshold", f"{group}:{tag}", x, fmt, written=repr(x)))
        cases.append(
            Case("fraction_threshold", f"{group}:{tag}:formula", x, fmt, formula=pin_formula(x))
        )

    for j in range(1, 7):
        x = 0.03125 - j * 2.0**-58
        _, j_exact = _deficits(x, 0, 16, 0.5)
        add("outlier", f"D16-W0-k0-j{j}-jx{j_exact:+.3f}-r{_deficit_ratio(j, 0.5):.4f}", x, 16)
    for d in (16, 8, 32, 10, 100, 1000, 7, 3, 2, 4):
        for w in (0, 1):
            for tag, x in _around_half(w, d, 0, range(1, 7)):
                add("k0", tag, x, d)
    for k in [*range(512, 1000, 7), 999, 998, 997, 996, 995]:
        for tag, x in _around_half(0, 1000, k, (2, 3)):
            add("sweep", tag, x, 1000)
    for k in range(1, 16):
        for tag, x in _around_half(0, 16, k, (1, 2, 3, 4)):
            add("d16", tag, x, 16)
    for k in range(64, 100):
        for tag, x in _around_half(0, 100, k, (2, 3)):
            add("d100", tag, x, 100)
    for w in (1, 12):
        for k in range(512, 1000, 21):
            for tag, x in _around_half(w, 1000, k, (2,)):
                add("w", tag, x, 1000)
    return Suite("fraction_threshold", tuple(cases), fast_cap=0)


def fraction_random(n_random: int = 3000, n_near: int = 300, seed: int = 20261024) -> Suite:
    """Random doubles under every fixed denominator (CAPTURING.md §2 item 22).

    ``n_random`` doubles, log-uniform in magnitude over [1e-3, 1e6] with a random sign, each under
    every format of ``_FIXED_FORMATS``; plus ``n_near`` doubles within ten ulps of a half step of
    a random format (whole part 0 to 999, random numerator), each under that format. The seed
    fixes the values; none of them was used to fit the rule. The first kind are read from the
    committed capture: ``10 ** x`` comes from the platform's math library, and its last digit
    differs between macOS and Linux.
    """
    import random

    formats = tuple(_FIXED_FORMATS.values())
    captured = ROOT / "tests" / "captures" / "fraction_random.tsv.gz"
    kept = {r.tag: r.value for r in read_rows(captured)[1]} if captured.exists() else {}
    rng = random.Random(seed)
    cases: list[Case] = []
    for i in range(n_random):
        x = 10 ** rng.uniform(-3, 6)
        if rng.random() < 0.5:
            x = -x
        x = cast("float", kept.get(f"random-{i}", x))
        cases.extend(Case("fraction_random", f"random-{i}", x, fmt) for fmt in formats)
    for i in range(n_near):
        fmt = rng.choice(formats)
        d = int(fmt.split("/")[1])
        w = rng.choice((0, 0, 1, 2, 7, 12, 99, 999))
        k = rng.randrange(d)
        x = w + (k + 0.5) / d
        rng.randint(-10, 10)  # drawn and unused when the values were first made; keeps the stream
        steps = rng.randint(-10, 10)
        for _ in range(abs(steps)):
            x = math.nextafter(x, math.inf if steps > 0 else -math.inf)
        if rng.random() < 0.3:
            x = -x
        cases.append(Case("fraction_random", f"near-{i}-D{d}-W{w}-k{k}-s{steps:+d}", x, fmt))
    return Suite("fraction_random", tuple(cases), fast_cap=0)


# --- hidden zeros: a sheet with showZeros="0" (probe) ---------------------------------------------

_HIDDEN_ZERO_FORMATS: tuple[str, ...] = (
    "General", "0", "0.00", "#,##0", "0%", "0.0E+00", "# ?/?", "m/d/yy", "h:mm", "[h]:mm", "@",
    '0;-0;"zero"', "0;-0;;@", "0;-0;0;@", '[=0]"z";0', '[<1]"small";0', '0;"neg"', '"x"0', '0"x"',
    "[Red]0", "General;General;General", '#,##0;(#,##0);"-"',
    '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', "0;-0", "0.00;-0.00;0.00",
)  # fmt: skip
_HIDDEN_ZERO_VALUES: tuple[tuple[str, object, str | None], ...] = (
    ("zero", 0, None),
    ("float-zero", 0.0, None),
    ("negative-zero", -0.0, None),
    ("tiny", 1e-10, None),
    ("negative-tiny", -1e-10, None),
    ("rounds-to-zero", 0.4, None),
    ("negative-rounds-to-zero", -0.4, None),
    ("rounds-to-zero-2dp", 0.004, None),
    ("half", 0.5, None),
    ("denormal", 5e-324, None),
    ("one", 1, None),
    ("text-zero", "0", None),
    ("true", True, None),
    ("false", False, None),
    ("formula-zero", 0.0, "=1-1"),
    ("formula-negative-zero", 0.0, "=-(1-1)"),
    # Excel calculates this as exactly 0 (a cancellation snapped to 0), not 5.55e-17: the
    # case holds the value Excel stores, as a reader of the file would pass it
    ("formula-cancels", 0.0, "=0.1+0.2-0.3"),
)


def _hidden_zero_cases(name: str) -> tuple[Case, ...]:
    cases = []
    for fmt in _HIDDEN_ZERO_FORMATS:
        for tag, value, formula in _HIDDEN_ZERO_VALUES:
            tag = f"formula:{formula}" if formula else tag
            cases.append(Case(name, tag, value, fmt, formula=formula))
    return tuple(cases)


def hidden_zeros() -> Suite:
    """What a sheet that hides zeros (``<sheetView showZeros="0">``) shows: exact zeros, values
    rounding to zero, a zero section with text, -0, text and booleans."""
    return Suite(
        "hidden_zeros", _hidden_zero_cases("hidden_zeros"), widths=(None, 12), show_zeros=False
    )  # fmt: skip


def hidden_zeros_control() -> Suite:
    """The same cases on a sheet that shows zeros, captured beside ``hidden_zeros``."""
    return Suite(
        "hidden_zeros_control", _hidden_zero_cases("hidden_zeros_control"), widths=(None, 12)
    )  # fmt: skip


SUITES: dict[str, Callable[[], Suite]] = {
    "huge_values": huge_values,
    "elapsed_decimals": elapsed_decimals,
    "advance_tenths11": advance_tenths11,
    "advance_tenths12": advance_tenths12,
    "general_sign_narrow": general_sign_narrow,
    "general_text_narrow": general_text_narrow,
    "merged11": merged11,
    "merged14": merged14,
    "empty_text": empty_text,
    "fraction_percent": fraction_percent,
    "text_function": text_function,
    "text_function1904": text_function1904,
    "letters": letters,
    "letters_upper": letters_upper,
    "letters1904": letters1904,
    "general_exponent3": general_exponent3,
    "general_exponent_sweep": general_exponent_sweep,
    "subnormal": subnormal,
    "capture2023_sample": capture2023_sample,
    "capture2026": capture2026,
    "width_general": width_general,
    "rounding_15digit": rounding_15digit,
    "numeric_core": numeric_core,
    "datetime": datetime_suite,
    "date1904": date1904,
    "conditions_rounding": conditions_rounding,
    "clock_boundaries": clock_boundaries,
    "scientific": scientific,
    "fraction": fraction,
    "clock_formulas": clock_formulas,
    "parser_check": parser_check,
    "lone_zero": lone_zero,
    "selection_fallback": selection_fallback,
    "colors": colors,
    "fraction_ties": fraction_ties,
    "width_fill": width_fill,
    "numeric_core_width": numeric_core_width,
    "text_overflow": text_overflow,
    "measure11": measure11,
    "measure12": measure12,
    "measure9": measure9,
    "measure10": measure10,
    "measure14": measure14,
    "measure16": measure16,
    "space_fill9": space_fill9,
    "space_fill10": space_fill10,
    "space_fill11": space_fill11,
    "space_fill12": space_fill12,
    "space_fill14": space_fill14,
    "space_fill16": space_fill16,
    "width_general14": width_general14,
    "column_file9": column_file9,
    "column_file10": column_file10,
    "column_file11": column_file11,
    "column_file12": column_file12,
    "column_file14": column_file14,
    "column_file16": column_file16,
    "column_default_base10_11": column_default_base10_11,
    "column_default_base10_14": column_default_base10_14,
    "column_default_dcw12_11": column_default_dcw12_11,
    "column_default_dcw843_14": column_default_dcw843_14,
    "column_narrow11": column_narrow11,
    "column_narrow14": column_narrow14,
    "limits": limits,
    "general_points9": general_points9,
    "general_points11": general_points11,
    "general_points12": general_points12,
    "general_points14": general_points14,
    "general_points16": general_points16,
    "general_literals_points": general_literals_points,
    "cell_font": cell_font,
    "general_cell_font": general_cell_font,
    "cell_font_numeric": cell_font_numeric,
    "general_zero_sign": general_zero_sign,
    "cell_font_styles": cell_font_styles,
    "general_cell_font_styles": general_cell_font_styles,
    "column_file_aptos_narrow11": column_file_aptos_narrow11,
    "general_points_aptos_narrow11": general_points_aptos_narrow11,
    "numeric_core_width_aptos_narrow11": numeric_core_width_aptos_narrow11,
    "error_width": error_width,
    "cell_font_arial": cell_font_arial,
    "general_cell_font_arial": general_cell_font_arial,
    "cell_font_large": cell_font_large,
    "numeric_core_width_arial10": numeric_core_width_arial10,
}


SUITES.update(_table_suites())
SUITES["fraction_threshold"] = fraction_threshold
SUITES["fraction_random"] = fraction_random
SUITES["hidden_zeros"] = hidden_zeros
# the larger sizes: the column conversion in the Normal font, and General against points (the
# grid of widths estimates the digit width as half the size, which the tables then measure)
for _size in (18, 20, 24):
    SUITES[f"column_file{_size}"] = lambda s=_size: _column_file(f"column_file{s}", s)
    SUITES[f"column_file_aptos_narrow{_size}"] = lambda s=_size: _column_file(
        f"column_file_aptos_narrow{s}", s, font_name="Aptos Narrow"
    )
    SUITES[f"general_points{_size}"] = lambda s=_size: _general_points(
        f"general_points{s}", s, s // 2
    )
SUITES["hidden_zeros_control"] = hidden_zeros_control
# Arial as the Normal font: the column conversion at every table size, General against points
for _size in _TABLE_SIZES:
    SUITES[f"column_file_arial{_size}"] = lambda s=_size: _column_file(
        f"column_file_arial{s}", s, font_name="Arial"
    )
for _size in (10, 11):
    SUITES[f"general_points_arial{_size}"] = lambda s=_size: _general_points(
        f"general_points_arial{s}", s, s // 2, font_name="Arial"
    )


_LINE_BREAKS: tuple[tuple[str, str], ...] = (
    ("\n", "CHAR(10)"),
    ("\r", "CHAR(13)"),
    ("\r\n", "CHAR(13)&CHAR(10)"),
    ("\t", "CHAR(9)"),
)
_LINE_BREAK_PAIRS: tuple[tuple[str, str], ...] = (("first", "second"), ("0", "0"), ("ab", "cd"))
_LINE_BREAK_FORMATS: tuple[str, ...] = ("@", "@* ", "@*0")


def _line_break_cases(name: str) -> tuple[Case, ...]:
    """Texts holding CR, LF, CR LF or a tab between two words, repeated 1, 2, 5 and 10 times so
    the break's advance shows as many digits; formula cells pin each character (the XML parser
    turns a stored CR into LF), and the plain texts without a break and one stored LF are the
    controls."""
    cases: list[Case] = []
    for fmt in _LINE_BREAK_FORMATS:
        for left, right in _LINE_BREAK_PAIRS:
            cases.append(Case(name, f"plain:{left}{right}", f"{left}{right}", fmt))
            cases.append(Case(name, f"stored-lf:{left}", f"{left}\n{right}", fmt))
            for char, excel in _LINE_BREAKS:
                for k in (1, 2, 5, 10):
                    sep = excel if k == 1 else f"REPT({excel},{k})"
                    formula = f'="{left}"&{sep}&"{right}"'
                    tag = f"formula:{formula}"
                    cases.append(Case(name, tag, f"{left}{char * k}{right}", fmt, formula=formula))
    return tuple(cases)


def line_breaks() -> Suite:
    """The advance Excel gives CR, LF, CR LF and a tab in text, by autofit and by fills
    of spaces and digits, in a Calibri 11 workbook."""
    return Suite(
        "line_breaks", _line_break_cases("line_breaks"), widths=(8, 12, 20, 30), measure=True
    )  # fmt: skip


def line_breaks_aptos_narrow() -> Suite:
    """The line-break suite in an Aptos Narrow 12 workbook (Excel's standard font)."""
    name = "line_breaks_aptos_narrow"
    return Suite(
        name, _line_break_cases(name), widths=(8, 12, 20, 30), measure=True, font_size=12,
        font_name="Aptos Narrow",
    )  # fmt: skip


SUITES["line_breaks"] = line_breaks


# Column-width edges: a column without <col> under other base widths and sizes, file widths
# written to four decimals on either side of a 1/256 step, and fills past 255 characters.
_DEFAULT_BASES: tuple[int, ...] = (6, 10, 12)
_DEFAULT_SIZES: tuple[int, ...] = (9, 11, 14, 16, 18, 24)


def _column_default(base: int, size: int) -> Suite:
    name = f"column_default_base{base}_{size}"
    return _column_file(name, size, sheet_format=(("baseColWidth", base),), widths=_DEFAULT_WIDTHS)


def _boundary_widths() -> tuple[float | None, ...]:
    """Widths whose four-decimal text lies just below or just above a 1/256 step, so that
    truncating and rounding to 1/256 differ, and the steps themselves as controls."""
    below: list[float] = []
    above: list[float] = []
    exact: list[float] = []
    for k in range(260, 256 * 40, 37):
        w = round(k / 256, 4)
        if w * 256 < k - 1e-9 and len(below) < 50:
            below.append(w)
        elif w * 256 > k + 1e-9 and len(above) < 50:
            above.append(w)
        elif len(exact) < 20:
            exact.append(k / 256)
    return tuple(sorted(below + above + exact))


def _column_boundary(size: int) -> Suite:
    name = f"column_boundary{size}"
    return _column_file(name, size, widths=_boundary_widths())


_LONG_FILL_CASES: tuple[tuple[str, object, str], ...] = (
    ("one-dash", 1, "0*-"),
    ("one-space", 1, "* 0"),
    ("text-dash", "abc", "@*-"),
    ("dash-text", "abc", "*-@"),
    ("one-period", 1, "0*."),
    ("one-zero", 1, "0*0"),
)


def long_fills() -> Suite:
    """Fills whose displayed text passes 255 characters as the column widens."""
    cases = tuple(Case("long_fills", tag, value, fmt) for tag, value, fmt in _LONG_FILL_CASES)
    return Suite("long_fills", cases, widths=(40, 60, 80, 100, 150, 200, 255), font_size=9)


for _base in _DEFAULT_BASES:
    for _size in _DEFAULT_SIZES:
        if (_base, _size) in ((10, 11), (10, 14)):
            continue  # column_default_base10_11 and _14 already hold these
        SUITES[f"column_default_base{_base}_{_size}"] = lambda b=_base, s=_size: _column_default(
            b, s
        )
for _size in (11, 16, 24):
    SUITES[f"column_boundary{_size}"] = lambda s=_size: _column_boundary(s)
SUITES["long_fills"] = long_fills
for _family, _size, _mdw in _HALF_POINT_FONTS:
    SUITES[f"column_half_points_{_family.lower()}{_size}"] = partial(
        _half_points, _family, _size, _mdw
    )
SUITES["line_breaks_aptos_narrow"] = line_breaks_aptos_narrow

LINE_FEED_FACES: tuple[str, ...] = (
    "Aptos", "Aptos Narrow", "Arial", "Arial Black", "Arial Narrow", "Book Antiqua",
    "Bookman Old Style", "Calibri", "Calibri Light", "Cambria", "Candara", "Century Gothic",
    "Comic Sans MS", "Consolas", "Courier New", "Garamond", "Georgia", "Haettenschweiler",
    "Impact", "Lucida Console", "Rockwell", "Tahoma", "Times New Roman", "Trebuchet MS",
    "Verdana",
)  # fmt: skip
LINE_FEED_REGULAR = ("Courier", "MS Sans Serif")  # measured on Windows in this style alone
# a size for each ppem from 11 to 32 at 96 dpi
LINE_FEED_SIZES: tuple[float, ...] = (
    8, 9, 10, 10.5, 11, 12, 13, 13.5, 14, 15, 16, 16.5, 17, 18, 19, 19.5, 20, 21, 22, 22.5, 23, 24,
)  # fmt: skip
LINE_FEED_STYLES: dict[str, tuple[bool, bool]] = {
    "line_feed_faces": (False, False),
    "line_feed_faces_bold": (True, False),
    "line_feed_faces_italic": (False, True),
    "line_feed_faces_bold_italic": (True, True),
}


def line_feed_faces(name: str) -> Suite:
    """What a line feed adds to a text's autofit width in each face, at 8 to 24 points.

    Texts of three ``m`` with a line feed between two, in cells of the face in a Calibri 11
    workbook; in Arial and Verdana 10 also tabs and repeats.
    """
    bold, italic = LINE_FEED_STYLES[name]
    faces = LINE_FEED_FACES + (LINE_FEED_REGULAR if not (bold or italic) else ())
    fonts = [CellFont(f, s, bold=bold, italic=italic) for f in faces for s in LINE_FEED_SIZES]
    cases = [Case(name, f"feed [{font.label}]", "mm\nm", "@", font=font) for font in fonts]
    cases += [
        Case(name, f"breaks [{font.label}]", "mm" + text + "m", "@", font=font)
        for font in (CellFont(f, 10, bold=bold, italic=italic) for f in ("Arial", "Verdana"))
        for text in ("\n\n", "\t", "\n\n\n\n")
    ]
    return Suite(name, tuple(cases), widths=(30,), measure=True)


for _name in LINE_FEED_STYLES:
    SUITES[_name] = partial(line_feed_faces, _name)
CARRIAGE_RETURN_STYLES: dict[str, tuple[bool, bool]] = {
    name.replace("line_feed", "carriage_return"): style for name, style in LINE_FEED_STYLES.items()
}


def carriage_return_faces(name: str) -> Suite:
    """The same for a carriage return, by a formula: stored, XML reads one as a line feed."""
    bold, italic = CARRIAGE_RETURN_STYLES[name]
    faces = LINE_FEED_FACES + (LINE_FEED_REGULAR if not (bold or italic) else ())
    formula = '="mm"&CHAR(13)&"m"'
    cases = tuple(
        Case(
            name,
            f"formula:{formula} [{font.label}]",
            "mm\rm",
            "@",
            formula=formula,
            font=font,
        )
        for font in (
            CellFont(f, s, bold=bold, italic=italic) for f in faces for s in LINE_FEED_SIZES
        )
    )
    return Suite(name, cases, widths=(30,), measure=True)


for _name in CARRIAGE_RETURN_STYLES:
    SUITES[_name] = partial(carriage_return_faces, _name)


def distinct_measure_cases(cases: Iterable[Case]) -> list[Case]:
    """The first case of each distinct (value, format, cell font), for the measure sheet."""
    seen: dict[tuple[str, str, str, CellFont | None, str | None], Case] = {}
    for case in cases:
        key = (case.value_type, case.value_repr, case.format, case.font, case.formula)
        seen.setdefault(key, case)
    return list(seen.values())


# fit and # decisions above 192 points (CAPTURING.md item 88): Calibri's autofit sums a run
# unrounded from 286 points, the other faces still round each glyph at 320 (item 82)
# sizes where rounding each digit and rounding the run's sum decide 10 to 14 rows differently
FIT_LARGE = {"Calibri": (194, 198, 287, 291, 318), "Arial": (195, 213, 292, 310, 317)}


def fit_large(family: str, size: int) -> Suite:
    """Runs of nines in ``0`` and ``#,##0`` at widths of 1 to 12 units, Normal font the face.

    At each width ``n`` the budget is ``n`` whole digits, so a run of ``n`` nines fits when each
    digit is rounded and may not when the run's sum is (a digit's advance is no whole point).
    """
    name = f"fit_large_{family.lower()}{size}"
    cases = [Case(name, f"nines{k} 0", 10**k - 1, "0") for k in range(1, 13)]
    cases += [Case(name, f"nines{k} #,##0", 10**k - 1, "#,##0") for k in range(4, 10)]
    return Suite(name, tuple(cases), widths=tuple(range(1, 13)), font_size=size, font_name=family)


for _family, _sizes in FIT_LARGE.items():
    for _size in _sizes:
        SUITES[f"fit_large_{_family.lower()}{_size}"] = lambda f=_family, s=_size: fit_large(f, s)


# Padding (`_x`): what autofit and the width decisions measure a pad as, for narrow and wide
# characters, leading, trailing and repeated, beside fills, in number, General and text sections
_PADDING_NUMBER_FORMATS: tuple[str, ...] = (
    "0_W", "0_i", "0_)", "0_W_W_W", "_W0", "0_M_M_M_M", "0_ ", "0__", "0_0", "0_.", "0_é",
    "#,##0.00_);(#,##0.00)", "0.00_W;-0.00_W", "[Red]0_W", "General_W", "_WGeneral",
    "0_W*-", "*-0_W", '0_W" x"',
)  # fmt: skip
_PADDING_TEXT_FORMATS: tuple[str, ...] = ("@_W", "@_W_W_W", "_W@", "@_i", "@_W*.")
_PADDING_NUMBERS: tuple[float, ...] = (7.0, 12345.0, -12345.678, 1234567.891)
_PADDING_TEXTS: tuple[str, ...] = ("abc", "Hello World")
_PADDING_WIDTHS: tuple[float, ...] = (3, 5, 8, 12, 16, 24)


def _padding_cases(name: str) -> tuple[Case, ...]:
    cases = [
        Case(name, f"pad:{fmt}", value, fmt)
        for fmt in _PADDING_NUMBER_FORMATS
        for value in _PADDING_NUMBERS
    ]
    cases += [
        Case(name, f"pad:{fmt}", text, fmt)
        for fmt in _PADDING_TEXT_FORMATS
        for text in _PADDING_TEXTS
    ]
    return tuple(cases)


def padding() -> Suite:
    """Pads under autofit and at widths, in a Calibri 11 workbook."""
    return Suite(
        "padding", _padding_cases("padding"), widths=(None, *_PADDING_WIDTHS), measure=True
    )  # fmt: skip


def padding_aptos_narrow() -> Suite:
    """The padding suite in an Aptos Narrow 12 workbook (Excel for Mac's standard font)."""
    name = "padding_aptos_narrow"
    return Suite(
        name, _padding_cases(name), widths=(None, *_PADDING_WIDTHS), measure=True,
        font_size=12, font_name="Aptos Narrow",
    )  # fmt: skip


SUITES["padding"] = padding
SUITES["padding_aptos_narrow"] = padding_aptos_narrow


# The blanks of a `?` placeholder: what autofit and the width decisions measure one as, in the
# accounting formats (beside `_)` and `_-`), in integers (grouped too), decimals and fractions
_BLANK_ACCOUNTING: tuple[str, ...] = (
    '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
    '_($* #,##0_);_($* \\(#,##0\\);_($* "-"_);_(@_)',
    '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
    '_($* #,##0.00_);_($* \\(#,##0.00\\);_($* "-"??_);_(@_)',
    '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-',
)
_BLANK_NUMBER: tuple[str, ...] = (
    "??0", "???", "?,???", "?,??0", "?????0", "0.??", "0.0?", "?.?", "??.??", "#,##0.??", "??0_)",
    "??_-", "0_-", '"-"??', '"x"??', '0" "', "?0%", "??0.0?E+00", "0.???_)",
)  # fmt: skip
_BLANK_FRACTION: tuple[str, ...] = (
    "# ?/?", "# ??/??", "# ???/???", "?/?", "# ?/8", "# ??/16", "??? ?/?", "# ?/?_)",
)  # fmt: skip
_BLANK_VALUES: tuple[float, ...] = (0.0, 7.0, 12.5, -12.5, 1234567.891)
_BLANK_FRACTIONS: tuple[float, ...] = (0.0, 5.0, 0.5, 12.25, -5.3333, 12.0625)
_BLANK_WIDTHS: tuple[float, ...] = (2, 3, 4, 6, 9, 14)
BLANK_FONTS: dict[str, tuple[str, int]] = {
    "blanks": ("Calibri", 11),
    "blanks_aptos_narrow12": ("Aptos Narrow", 12),
    "blanks_arial10": ("Arial", 10),
    "blanks_courier_new10": ("Courier New", 10),
    "blanks_verdana10": ("Verdana", 10),
    "blanks_georgia11": ("Georgia", 11),
}


def blanks(name: str) -> Suite:
    """``?`` blanks under autofit and at widths, in a workbook of one Normal font.

    Digits are more than twice a space in some of the fonts and less in others, and Georgia's
    digits differ among themselves. Two cells carry a font of their own.
    """
    cases = [
        Case(name, f"blank:{fmt}", value, fmt)
        for fmt in _BLANK_ACCOUNTING
        for value in (*_BLANK_VALUES, -1234567.891, "abc")
    ]
    cases += [
        Case(name, f"blank:{fmt}", value, fmt) for fmt in _BLANK_NUMBER for value in _BLANK_VALUES
    ]
    cases += [
        Case(name, f"blank:{fmt}", value, fmt)
        for fmt in _BLANK_FRACTION
        for value in _BLANK_FRACTIONS
    ]
    fonts = (CellFont("Arial", 16), CellFont("Georgia", 11, bold=True, italic=True))
    cases += [
        Case(name, f"blank:{fmt} [{font.label}]", 0.0, fmt, font=font)
        for font in fonts
        for fmt in (_BLANK_ACCOUNTING[2], "??0", "# ??/??")
    ]
    face, size = BLANK_FONTS[name]
    return Suite(
        name, tuple(cases), widths=(None, *_BLANK_WIDTHS), measure=True,
        font_size=size, font_name=face,
    )  # fmt: skip


for _name in BLANK_FONTS:
    SUITES[_name] = partial(blanks, _name)


# Fonts so small that a character's width rounds to nothing (CAPTURING.md section 2 item 142):
# cells of 1 to 5 points in a Calibri 11 workbook, workbooks whose Normal font is 1 point, and
# fills with a line break or a tab, which has no width in Calibri at any size
_TINY_VALUES: tuple[tuple[str, object, str], ...] = (
    ("fill-space", 5, "* 0"),
    ("fill-dash", 5, "0*-"),
    ("fill-dot", "Total", "@*."),
    ("fill-x", 5, "*x0"),
    ("fill-general", 1234.5, "*-General"),
    ("comma", 1234567.891, "#,##0.00"),
    ("digits12", 888888888888, "0"),
    ("digits200", 5, "0" * 200),
    ("general-7.3", 1234567.891, "General"),
    ("general-neg", -0.000123, "General"),
    ("general-kg", 1234567.891, 'General" kg"'),
    ("date", 36529, "dddd, mmmm d, yyyy"),
)
_TINY_FACES = ("Calibri", "Arial", "Arial Narrow", "Times New Roman", "Verdana", "Haettenschweiler")
_TINY_SIZES = (1, 1.5, 2, 2.5, 3, 4, 5)
_TINY_WIDTHS = (0.5, 1, 2, 5, 8, 20)


def tiny_cells() -> Suite:
    """Cells of 1 to 5 points under a Calibri 11 Normal font."""
    fonts = tuple(CellFont(face, size) for face in _TINY_FACES for size in _TINY_SIZES)
    cases = _cell_font_cases("tiny_cells", fonts, _TINY_VALUES)
    return Suite("tiny_cells", cases, widths=_TINY_WIDTHS)


def _tiny_normal(name: str, face: str) -> Suite:
    cases = tuple(Case(name, tag, value, fmt) for tag, value, fmt in _TINY_VALUES)
    widths = (1, 2, 5, 8, 20, 60, 120)
    return Suite(name, cases, widths=widths, font_size=1, font_name=face)


def fill_breaks() -> Suite:
    """Fills with a tab or a line feed under Calibri 11 and Arial 11, and with a carriage return
    under Calibri 11, which gives it no width."""
    fonts = (None, CellFont("Arial", 11))
    values = tuple(
        (f"{tag}-{kind}", value, fmt.replace("^", char))
        for tag, char in (("tab", "\t"), ("lf", "\n"), ("cr", "\r"))
        for kind, value, fmt in (("number", 5, "*^0"), ("text", "Total", "@*^"))
    )
    cases = tuple(
        c
        for c in _cell_font_cases("fill_breaks", fonts, values)
        if c.font is None or not c.tag.startswith("cr-")
    )
    return Suite("fill_breaks", cases, widths=(2, 8, 20))


TINY_SUITES: tuple[str, ...] = (
    "tiny_cells",
    "tiny_normal_calibri",
    "tiny_normal_arial_narrow",
)
SUITES["tiny_cells"] = tiny_cells
SUITES["tiny_normal_calibri"] = lambda: _tiny_normal("tiny_normal_calibri", "Calibri")
SUITES["tiny_normal_arial_narrow"] = lambda: _tiny_normal(
    "tiny_normal_arial_narrow", "Arial Narrow"
)
SUITES["fill_breaks"] = fill_breaks


# Cells whose padding is smaller than the Normal font's (CAPTURING.md section 2 item 142): a digit
# of 4 or less beside Calibri 11's 6, and cells of ordinary sizes under two larger Normal fonts
_SMALL_CELL_FONTS: tuple[CellFont, ...] = (
    *(CellFont("Calibri", s) for s in (6, 6.5, 7, 7.5, 8, 8.5, 9)),
    CellFont("Calibri", 8, italic=True),
    *(CellFont("Arial", s) for s in (6, 7, 8)),
)
_UNDER_LARGE_FONTS: tuple[CellFont | None, ...] = (
    None,
    *(CellFont("Calibri", s) for s in (8, 9, 11, 14)),
    CellFont("Calibri", 11, italic=True),
    CellFont("Arial", 10),
    CellFont("Arial", 14),
)
SMALLER_CELL_SUITES: dict[str, tuple[str, int, int]] = {  # Normal font and its Mac digit
    "cell_font_small": ("Calibri", 11, 6),
    "cell_font_under_arial12": ("Arial", 12, 7),
    "cell_font_under_calibri20": ("Calibri", 20, 10),
}


def _smaller_cells(name: str) -> Suite:
    face, size, digit = SMALLER_CELL_SUITES[name]
    fonts = _SMALL_CELL_FONTS if name == "cell_font_small" else _UNDER_LARGE_FONTS
    cases = _cell_font_cases(name, fonts, _CELL_FONT_VALUES)
    widths = tuple(round(k / digit, 2) for k in range(digit, 60, 2))
    return Suite(name, cases, widths=widths, font_size=size, font_name=face)


for _name in SMALLER_CELL_SUITES:
    SUITES[_name] = lambda n=_name: _smaller_cells(n)


# Text under 8 points on Windows (CAPTURING.md section 2 item 144): cells of 5 to 7.5 points in four
# styles under Calibri 11, and workbooks whose Normal font is that small
_SMALL_TEXT_VALUES: tuple[tuple[str, object, str], ...] = (
    *_CELL_FONT_VALUES,
    ("fill-dot", "Total", "@*."),
    ("fill-i", 1, "*i0"),
    ("fill-W", 1, "*W0"),
    ("fill-eacute", 1, "*\u00e90"),
    ("accents", "Soci\u00e9t\u00e9 G\u00e9n\u00e9rale", "@*."),
    ("euro", 1234.5, "#,##0.00 \u20ac"),
)
_SMALL_TEXT_FACES = (
    "Calibri", "Aptos Narrow", "Arial", "Times New Roman", "Verdana", "Courier New",
    "MS Sans Serif",
)  # fmt: skip
_SMALL_TEXT_STYLES = ((False, False), (True, False), (False, True), (True, True))
SMALL_TEXT_NORMALS: dict[str, tuple[str, int]] = {
    "small_normal_calibri6": ("Calibri", 6),
    "small_normal_arial7": ("Arial", 7),
    "small_normal_verdana5": ("Verdana", 5),
}


def small_cells() -> Suite:
    """Seven faces at 6 and 7.5 points, and Calibri and Arial at 5 to 7.5 in every style."""
    fonts = [CellFont(face, size) for face in _SMALL_TEXT_FACES for size in (6, 7.5)]
    fonts += [
        CellFont(face, size, bold, italic)
        for face in ("Calibri", "Arial")
        for size in (5, 6, 7, 7.5)
        for bold, italic in _SMALL_TEXT_STYLES
        if bold or italic or size in (5, 7)
    ]
    cases = _cell_font_cases("small_cells", tuple(fonts), _SMALL_TEXT_VALUES)
    widths = tuple(round(k / 7, 2) for k in range(7, 127, 5))
    return Suite("small_cells", cases, widths=widths, measure=True)


def _small_normal(name: str) -> Suite:
    face, size = SMALL_TEXT_NORMALS[name]
    fonts = (None, CellFont("Calibri", 11), CellFont(face, size, bold=True))
    cases = _cell_font_cases(name, fonts, _SMALL_TEXT_VALUES)
    widths = (0.5, 1, 2, 3, 4.5, 6, 8, 8.43, 11, 14, 17.5, 22, 30)
    return Suite(name, cases, widths=widths, measure=True, font_size=size, font_name=face)


for _name in SMALL_TEXT_NORMALS:
    SUITES[_name] = lambda n=_name: _small_normal(n)
SUITES["small_cells"] = small_cells
SUITES["column_file_calibri7"] = lambda: _column_file("column_file_calibri7", 7)
SUITES["column_file_arial6"] = lambda: _column_file("column_file_arial6", 6, font_name="Arial")
SMALL_TEXT_SUITES: tuple[str, ...] = (
    "small_cells",
    *SMALL_TEXT_NORMALS,
    "column_file_calibri7",
    "column_file_arial6",
)

from capture import regional_cases  # noqa: E402, F401  (it adds its suites to SUITES)
