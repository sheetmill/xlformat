"""Apply Excel number-format strings to values and get the text Excel displays.

Pure Python, no runtime dependencies. ``format_value`` returns the plain string;
``format_cell`` returns a ``FormattedCell`` with color, alignment, fill and overflow
information. ``NumberFormat.parse`` gives the compiled format. See ``ARCHITECTURE.md``.
"""

from __future__ import annotations

from xlformat import _render
from xlformat._assemble import FormattedCell
from xlformat._autofit_rows import RowCell, WrappedLine, autofit_height, wrap_lines
from xlformat._builtin import BUILTIN_FORMATS, BuiltinFormat, builtin_format
from xlformat._error_values import ExcelError
from xlformat._errors import FormatError
from xlformat._grid import DrawingAnchor, SheetGrid
from xlformat._measure import (
    ColumnMetrics,
    Font,
    FontSpec,
    InkMetrics,
    Measure,
    RowMetrics,
    RuleMetrics,
    TextInsets,
    VerticalMetrics,
    autofit_width,
    column_metrics,
    column_metrics_from_points,
    digit_width,
    drawing_baselines,
    fallback_font,
    file_column_metrics,
    font_substitutes,
    glyph_widths,
    ink_metrics,
    measured_fonts,
    overhang,
    row_metrics,
    rule_metrics,
    text_insets,
    text_width,
    vertical_metrics,
)
from xlformat._notes import NoteMetrics, note_metrics
from xlformat._palette import DEFAULT_PALETTE, section_rgb
from xlformat._parser import NumberFormat, Section, SectionKind
from xlformat._pivot import ShowDetailsWidths, pivot_label_width, show_details_widths
from xlformat._platform import (
    DEFAULT_PLATFORM,
    Platform,
    RegionalSettings,
    check_platform,
    check_regional,
)
from xlformat._quirks import Quirks
from xlformat._regions import FormatLetters
from xlformat._text_codes import read_code
from xlformat._typed import typed_width

__version__ = "0.19.0"

__all__ = [
    "BUILTIN_FORMATS",
    "DEFAULT_PALETTE",
    "DEFAULT_PLATFORM",
    "BuiltinFormat",
    "ColumnMetrics",
    "DrawingAnchor",
    "ExcelError",
    "Font",
    "FormatError",
    "FormatLetters",
    "FormattedCell",
    "InkMetrics",
    "NoteMetrics",
    "NumberFormat",
    "Platform",
    "Quirks",
    "RegionalSettings",
    "RowCell",
    "RowMetrics",
    "RuleMetrics",
    "Section",
    "SectionKind",
    "SheetGrid",
    "ShowDetailsWidths",
    "TextInsets",
    "VerticalMetrics",
    "WrappedLine",
    "__version__",
    "autofit_height",
    "autofit_width",
    "builtin_format",
    "column_metrics",
    "column_metrics_from_points",
    "digit_width",
    "displayed_number",
    "drawing_baselines",
    "fallback_font",
    "file_column_metrics",
    "font_substitutes",
    "format_cell",
    "format_value",
    "glyph_widths",
    "ink_metrics",
    "measured_fonts",
    "note_metrics",
    "overhang",
    "pivot_label_width",
    "row_metrics",
    "rule_metrics",
    "section_rgb",
    "show_details_widths",
    "text_function",
    "text_insets",
    "text_width",
    "typed_width",
    "vertical_metrics",
    "wrap_lines",
]


def format_value(
    value: object,
    format_string: str = "General",
    *,
    width: int | None = None,
    column_width: float | None = None,
    font: FontSpec | None = None,
    normal_font: FontSpec | None = None,
    measure: Measure | None = None,
    date1904: bool = False,
    show_zeros: bool = True,
    quirks: Quirks | None = None,
    platform: str | Platform | None = None,
    regional_settings: RegionalSettings | None = None,
) -> str:
    """Return the text Excel displays for ``value`` under ``format_string``.

    Args:
        value: ``int``, ``float``, ``Decimal``, ``bool``, ``str``, ``None``, ``date``,
            ``datetime``, ``time``, ``timedelta`` or :class:`ExcelError`. An error shows its
            own text under any format, centered, and overflows to ``#`` like a number.
        format_string: An Excel number format; ``""`` means ``General``.
        width: Character mode: the width in characters, or ``None`` for the unconstrained
            rendering (``*`` fills emit nothing, ``_x`` pads one space, overflow is 255 ``#``).
        column_width: Excel mode: the column width in Column Width dialog units; the text is
            measured with the glyph table of ``font`` as Excel on ``platform`` does, so overflow,
            ``#`` and fill counts and General digit reduction match the sheet. Not with ``width``.
        font: The cell's font for Excel mode, a name, ``(name, size)`` or :class:`Font`; default
            ``("Calibri", 11)``, openpyxl's workbook default. The text is measured in it. On the
            Mac the families of ``measured_fonts(platform="mac")`` are measured in four styles at
            any size (captured to 192 points and at 383, 397 and 409, the sizes between by the
            same rule); on Windows the families
            of ``measured_fonts(platform="windows")`` at 1 to 24 points and the half sizes
            between, at Excel's own font sizes to 72, and by the face's own proportions at the
            others above 24; other fonts raise ``LookupError``.
            Line breaks and tabs measure as :func:`text_width` says; glyphs beyond the cp1252
            characters measure as the widest digit, except the narrow no-break space (U+202F).
        normal_font: The workbook's Normal font for Excel mode, whose digit width sets the
            column (one unit of ``column_width``); default ``font``.
        measure: A custom text measure for ``width``, whose units then also apply to ``width``.
        date1904: Use the 1904 date system for dates and serials.
        show_zeros: False for a sheet that hides zeros (``showZeros="0"``, Excel's "Show a zero
            in cells that have zero value" turned off): a number equal to 0, ``-0.0``
            included, shows nothing under a format of fewer than three sections. A format
            with a zero section shows it as usual, and so does a value that only rounds to 0.
            Pass the value as stored.
        quirks: Which Excel quirks to reproduce; ``None`` means ``Quirks.EXCEL``.
        platform: Where the sheet is viewed: ``"windows"``, ``"mac"`` or a :class:`Platform`;
            ``None`` means the default, ``"windows"`` (Excel for Windows at 96 dpi; another
            resolution raises ``LookupError``). Pass ``"mac"`` for Excel for Mac.
        regional_settings: The viewer's :class:`RegionalSettings`; ``None`` means en-US, and
            a field the settings leave out is the platform's.

    Raises:
        FormatError: The format string is one Excel refuses to open from a file.
        TypeError: ``value`` has an unsupported type.
        ValueError: ``value`` is NaN or infinite.
    """
    check_platform(platform, "format_value", windows=True)
    return NumberFormat.parse(format_string).format(
        value,
        width=width,
        column_width=column_width,
        font=font,
        normal_font=normal_font,
        measure=measure,
        date1904=date1904,
        show_zeros=show_zeros,
        quirks=quirks,
        platform=platform,
        regional_settings=regional_settings,
    )


def displayed_number(
    value: int | float, format_string: str, *, date1904: bool = False, quirks: Quirks | None = None
) -> float:
    """Return the number a cell shows for ``value`` under ``format_string``.

    What Excel stores with Set precision as displayed (``fullPrecision="0"``): a formula's
    numeric result, and a number entered, as its cell displays it. The section the value takes
    (by its sign, or a condition such as ``[>100]``) rounds it:

    - a number section to its digits, half away from zero from the value's 15-digit decimal
      (``1.005`` under ``0.00`` is ``1.01``), a percent divided back by 100 (``0.125`` under
      ``0%`` is ``0.13``), a thousands comma at the end multiplied back by 1000 (``1234567``
      under ``0,`` is ``1235000``);
    - a fraction to the fraction shown (``0.3`` under ``# ?/?`` is ``2/7``, ``1.23456`` under
      ``?/100`` is ``1.23``), scientific notation to its mantissa's digits;
    - General, alone or among literals, to 15 significant digits, whatever a column's width.

    The section is the one the value takes before rounding (``100.004`` under ``[>100]0.00`` is
    ``100``), and a value a lone condition refuses, which the cell draws as General, still takes
    that section's rounding (``1/3`` under ``[>100]0.00`` is ``0.33``). The value keeps its sign,
    though a negative section draws its own (``-1.005`` under ``0.00;(0.00)`` is ``-1.01``). It
    keeps its 15 significant digits, as under General, under a date, time or elapsed-time section
    (``1/3`` under ``h:mm`` or ``[h]:mm`` is ``0.333333333333333``), a text format (``@``), and a
    section that shows no digits: one of literals only (``0`` under ``0;-0;"zero"`` stays ``0``),
    the empty one (``;;;``) and where the format shows ``#``, the last two not captured. Evidence:
    xlrecalc's capture ``precision``, on both platforms, which store the same values: the first
    formats (`Mac`__, `Windows`__) and four more (`Mac`__, `Windows`__).

    __ https://github.com/sheetmill/xlrecalc/blob/5255bcdbedafa1634eec41c534fb72464e977c92/tests/captures/precision.tsv
    __ https://github.com/sheetmill/xlrecalc/blob/5255bcdbedafa1634eec41c534fb72464e977c92/tests/captures/windows/precision.tsv
    __ https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/precision.tsv
    __ https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/windows/precision.tsv

    Args:
        value: An ``int`` or a ``float``.
        format_string: An Excel number format.
        date1904: The workbook uses the 1904 date system.
        quirks: The quirk settings; ``None`` means ``Quirks.EXCEL``.

    Returns:
        The number shown, as a ``float``.

    Raises:
        TypeError: ``value`` is not an ``int`` or a ``float`` (a ``bool`` included).
        FormatError: ``format_string`` is not a valid format.
    """
    return NumberFormat.parse(format_string).displayed_number(
        value, date1904=date1904, quirks=quirks
    )


def text_function(
    value: object,
    format_string: str,
    *,
    date1904: bool = False,
    quirks: Quirks | None = None,
    platform: str | Platform | None = None,
    regional_settings: RegionalSettings | None = None,
) -> str | ExcelError:
    """Return what Excel's ``TEXT`` function returns for ``value`` under ``format_string``.

    The text a cell of no particular width shows, but for what ``TEXT`` does differently: a
    ``None`` value (a blank cell) is 0, an :class:`ExcelError` value is returned as it is, the
    empty format gives the empty text for a number (``-`` for a negative one) and leaves text and
    booleans as they are, and a format Excel refuses, or a value the format cannot show (a
    negative date), gives ``ExcelError.VALUE`` rather than raising or showing ``#``.

    Text that reads as a number stays text here: a caller evaluating ``TEXT("12", "0.00")``
    converts it first.

    Args:
        value: What :func:`format_value` accepts.
        format_string: The format as a formula holds it, read by the letters and separators of
            ``regional_settings``: ``"TT.MM.JJJJ"`` under German ones, where a cell's stored format
            is always ``dd.mm.yyyy``.
        date1904: The workbook uses the 1904 date system.
        quirks: The quirk settings; ``None`` means ``Quirks.EXCEL``.
        platform: Where the sheet is viewed: ``"windows"``, ``"mac"`` or a :class:`Platform`;
            ``None`` means the default, ``"windows"``. In en-US ``TEXT`` gives the same text on
            both (CAPTURING.md section 2 item 72); in another region a name or half day may differ,
            and it chooses the regional settings' default.
        regional_settings: The viewer's :class:`RegionalSettings`; ``None`` means en-US, and
            a field the settings leave out is the platform's.

    Returns:
        The text as a ``str``, or an :class:`ExcelError`.
    """
    p = check_platform(platform, "text_function", windows=True)
    regional = check_regional(regional_settings, p)
    if isinstance(value, ExcelError):
        return value
    if format_string == "":
        return _render.text_function_empty_format(value, date1904=date1904, quirks=quirks)
    try:
        fmt = read_code(format_string, regional, mac=p.name == "mac")
    except FormatError:
        return ExcelError.VALUE
    return fmt.text_function(
        value,
        date1904=date1904,
        quirks=quirks,
        platform=platform,
        regional_settings=regional,
    )


def format_cell(
    value: object,
    format_string: str = "General",
    *,
    width: int | None = None,
    column_width: float | None = None,
    font: FontSpec | None = None,
    normal_font: FontSpec | None = None,
    measure: Measure | None = None,
    date1904: bool = False,
    show_zeros: bool = True,
    quirks: Quirks | None = None,
    platform: str | Platform | None = None,
    regional_settings: RegionalSettings | None = None,
) -> FormattedCell:
    """Like :func:`format_value` but return a :class:`FormattedCell` with display details."""
    check_platform(platform, "format_cell", windows=True)
    return NumberFormat.parse(format_string).format_cell(
        value,
        width=width,
        column_width=column_width,
        font=font,
        normal_font=normal_font,
        measure=measure,
        date1904=date1904,
        show_zeros=show_zeros,
        quirks=quirks,
        platform=platform,
        regional_settings=regional_settings,
    )
