"""The width a column takes when a number is typed into it (CAPTURING.md section 2 item 127).

``typed_width`` is public; ``widened`` is its rule, which Show Details' values follow too
(:func:`xlformat.show_details_widths`, item 126).
"""

from __future__ import annotations

from collections.abc import Callable
from decimal import ROUND_HALF_UP, Decimal, localcontext

from xlformat._error_values import ExcelError
from xlformat._measure import (
    Font,
    FontSpec,
    autofit_unbroken,
    column_padding,
    digit_width,
    resolve_font,
    text_width,
)
from xlformat._number import general_text
from xlformat._parser import NumberFormat
from xlformat._platform import Platform, RegionalSettings, check_platform, check_regional
from xlformat._values import normalize

# a target widens its column when its autofit width less this reaches it, in device units
AUTOFIT_EXTRA = 2
_WHOLE_BELOW = 10_000  # a smaller number widens its column to the rounded integer alone
_SMALL = Decimal("0.001")  # from here to 1 a number never widens its column
_ONE_DIGIT = Decimal("0.0001")  # from here to _SMALL it widens it to one digit
_SHORTEST = 5  # characters of the shortest exponent form, ``1E-05``


def typed_width(
    value: object,
    number_format: str = "General",
    font: FontSpec | None = None,
    *,
    column_points: float,
    normal_font: FontSpec | None = None,
    platform: str | Platform | None = None,
    regional_settings: RegionalSettings | None = None,
) -> float | None:
    """The width Excel gives a column when a number is typed into it, or ``None`` if it stays.

    For a number a person or a program enters; for AutoFit, which fits a column to the cells it
    already holds, call :func:`autofit_width`.

    Excel widens a column whose width nobody set by hand when a typed number, or a typed
    formula's result, does not fit it. The value needs more room when the autofit width of its
    target text, less two device units, reaches the column's width; the column then takes that
    autofit width. The target depends on the number and its format:

    - A format without ``General`` in it (``0.00``, accounting, dates, fractions, ``[h]:mm``):
      the whole text shown. A negative number under a date format, which shows ``####`` at any
      width, widens nothing.
    - The plain ``General`` format, an integer or a number shown with an exponent: its text,
      as ``autofit_width(..., general_number=True)`` measures it.
    - Plain ``General``, with decimals: nothing while the number rounded to an integer fits.
      Otherwise that integer under 10,000 (``1234.5678`` to ``1235``), and from 10,000 the
      fewest decimals that leave one not zero (``123456.789`` to ``123456.8``). Between -1 and
      1 only numbers closer to zero than 0.001 ever widen a column.
    - ``General`` within a longer format (``General" kg"``, ``[Red]General``, ``General;-General``):
      the number shrinks to its column, so only its shortest exponent form with the format's
      other characters (``1E+08 kg``) widens it.
    - A logical value or an error: its text. Text and ``None`` never widen a column.

    Whether the column's width was set by hand, which typing never changes, is the caller's to
    know. One thing Excel does is left out: a number typed straight after one shown with an
    exponent can widen its column where this function says it stays (``1234567.891`` in eight
    characters on Windows), since Excel's answer then depends on the entry before.

    Args:
        value: What the cell holds, as :func:`format_value` takes it (a formula's result).
        number_format: The cell's number format, after Excel gave the entry its own (a typed
            ``$5`` makes the cell a currency one).
        font: The cell's font; ``None`` means the Normal font.
        column_points: The column's width in points (:func:`file_column_metrics`' ``points``).
        normal_font: The workbook's Normal font; default ``("Calibri", 11)``.
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the default,
            ``"windows"``.
        regional_settings: The viewer's :class:`RegionalSettings`, whose separators and names the
            text shows; ``None`` means en-US.

    Returns:
        The column's new width in points (:func:`column_metrics_from_points` gives the width a
        file stores), or ``None`` when it stays. With several cells in a column, the widest.

    Captured with real keystrokes on both platforms under twelve Normal fonts, in columns of two
    to ten characters (CAPTURING.md section 2 item 127).

    Raises:
        LookupError: A font, style or size xlformat has no advances for
            (:func:`measured_fonts`), or a format whose rule is not captured: ``General``
            within a longer format for a number between -10,000 and 10,000 that does not fit
            whole, and a number under a text format. ``autofit_width`` of the cell's
            ``autofit_text`` (:func:`format_cell`) is then the widest the column could become.
        FormatError: The format string is one Excel refuses to open from a file.
        TypeError: ``value`` has an unsupported type.
        ValueError: The platform is unknown.
    """
    p = check_platform(platform, "typed_width", windows=True)
    normal = resolve_font(normal_font, p)
    own = normal if font is None else resolve_font(font, p)
    if value is None or isinstance(value, str):
        return None
    regional = check_regional(regional_settings, p)
    return widened(value, number_format, own, normal, column_points, p, regional)


def widened(
    value: object,
    number_format: str,
    font: Font,
    normal: Font,
    room: float,
    p: Platform,
    regional: RegionalSettings,
) -> float | None:
    """The points ``value`` widens a column of ``room`` points to; ``None``: it stays.

    ``regional`` is resolved. The rule reads a number's text with a point; what is measured has the
    viewer's.
    """
    point = regional.decimal_separator or "."
    unit = 1 / p.scale
    column = round(room * p.scale, 6)

    def width(text: str, *, general: bool = False) -> int:
        if general:
            text = text.replace(".", point)
        return round(autofit_unbroken(text, font, normal, p, general_number=general) * p.scale)

    def needed(units: int) -> float | None:
        return units * unit if units - AUTOFIT_EXTRA >= column else None

    if isinstance(value, bool | str | ExcelError):
        return needed(width(str(value).upper() if isinstance(value, bool) else str(value)))
    fmt = NumberFormat.parse(number_format)
    number = normalize(value).number
    if number is None:  # an empty cell
        return None
    if not fmt.is_general or fmt.sections[0].color is not None:  # [Red]General is not plain
        return needed(_format_target(number_format, value, number, column, p, width, regional))
    size, text = abs(number), general_text(number)
    if 0 < size < 1:
        if size >= _SMALL or needed(width(text, general=True)) is None:
            return None
        # a column without room for an exponent form shows 0, which fits
        digit = digit_width(font, platform=p) * p.scale
        minus = text_width("-", font, platform=p) * p.scale if number < 0 else 0.0
        short = column - column_padding(digit) - (1 if p.name == "mac" else 0)
        if round(_SHORTEST * digit + minus, 6) > short:
            return None
        return needed(width(text if size < _ONE_DIGIT else _fixed(number, 4), general=True))
    if "E" in text or "." not in text:
        return needed(width(text, general=True))
    whole = width(_fixed(number, 0), general=True)
    if size < _WHOLE_BELOW:
        return needed(whole)
    if whole - AUTOFIT_EXTRA + 1 < column:
        return None
    for places in range(1, len(text.partition(".")[2])):
        shown = _fixed(number, places)
        if shown.partition(".")[2].strip("0"):
            text = shown
            break
    return width(text, general=True) * unit


def _fixed(number: Decimal, places: int) -> str:
    """``number`` with ``places`` decimals, a half rounded away from zero."""
    return f"{number.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP):f}"


def _format_target(
    number_format: str,
    value: object,
    number: Decimal,
    column: float,
    p: Platform,
    width: Callable[[str], int],
    regional: RegionalSettings,
) -> int:
    """The autofit width in device units of what a format other than ``General`` must show."""
    fmt = NumberFormat.parse(number_format)
    cell = fmt.format_cell(value, platform=p, regional_settings=regional)
    if cell.overflow:  # it shows #### at any width
        return 0
    full = width(cell.autofit_text)
    if full - AUTOFIT_EXTRA < column or not (
        fmt.is_text or any(section.has_general for section in fmt.sections)
    ):
        return full
    shown = general_text(abs(number)).replace(".", regional.decimal_separator or ".")
    if not fmt.is_text and abs(number) >= _WHOLE_BELOW and cell.autofit_text.count(shown) == 1:
        with localcontext() as context:
            context.prec, context.rounding = 1, ROUND_HALF_UP
            digit, exponent = (+abs(number)).as_tuple().digits[0], (+abs(number)).adjusted()
        return width(cell.autofit_text.replace(shown, f"{digit}E+{exponent:02d}"))
    msg = (
        f"the width a number typed under the format {number_format!r} gives its column is not "
        "captured for a number under 10,000 that does not fit whole, nor under a text format; "
        "autofit_width of the cell's autofit_text is the widest it could be"
    )
    raise LookupError(msg)
