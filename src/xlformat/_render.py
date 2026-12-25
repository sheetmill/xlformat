"""Section selection and dispatch to the renderers. See ``ARCHITECTURE.md`` section 4."""

from __future__ import annotations

import math
from dataclasses import replace
from decimal import Decimal, localcontext
from functools import lru_cache

from xlformat._assemble import Align, FormattedCell, assemble, overflow
from xlformat._datetime import render_datetime
from xlformat._error_values import ExcelError
from xlformat._fraction import fraction_parts, render_fraction
from xlformat._measure import (
    FontSpec,
    Measure,
    character_measure,
    column_padding,
    column_points,
    column_units,
    fitted_font,
    font_overhang,
    glyph_measure,
)
from xlformat._number import (
    general_text,
    mantissa_spec,
    render_number,
    render_scientific,
    rounded_number,
    scientific_parts,
)
from xlformat._parser import NumberFormat, Piece, Section, SectionKind
from xlformat._platform import _MAC, Platform
from xlformat._quirks import Quirks
from xlformat._shown import EN_US, Shown
from xlformat._text import render_text_section
from xlformat._values import Kind, normalize


def _holds(section: Section, x: Decimal) -> bool:
    assert section.condition is not None
    op, rhs = section.condition
    if op == "<":
        return x < rhs
    if op == "<=":
        return x <= rhs
    if op == ">":
        return x > rhs
    if op == ">=":
        return x >= rhs
    if op == "<>":
        return x != rhs
    return x == rhs


def _implies_negative(section: Section) -> bool:
    """True when the section's condition can only hold for negative numbers.

    Excel then treats the section like the implicit negative section and drops the sign:
    ``[<0]0.0`` shows ``1.0`` for -1, ``[<=-1]0`` shows ``1``, but ``[<=0]0`` shows ``-1``.
    """
    assert section.condition is not None
    op, rhs = section.condition
    return (op == "<" and rhs <= 0) or (op == "<=" and rhs < 0)


def _complement_non_positive(section: Section) -> bool:
    """True when every value failing the section's condition is zero or negative."""
    assert section.condition is not None
    op, rhs = section.condition
    return op in (">", ">=") and rhs <= 0


class Overflow:
    """Marker: the value cannot be shown by the format (renders as a run of ``#``)."""


OVERFLOW = Overflow()


def select(fmt: NumberFormat, x: Decimal) -> tuple[Section | Overflow | None, bool]:
    """Choose the section for a number.

    Returns the section (None means General, ``OVERFLOW`` means a ``#`` run) and whether the
    sign is kept. Every branch is pinned by captured rows (``ARCHITECTURE.md`` section 4;
    suites ``numeric_core``, ``conditions_rounding``, ``lone_zero``, ``selection_fallback``).
    """
    numeric = fmt.numeric
    n = len(numeric)
    if n == 0:
        return None, True
    s0 = numeric[0]
    conditioned0 = s0.condition is not None
    conditioned1 = n >= 2 and numeric[1].condition is not None
    if not conditioned0 and not conditioned1:
        # The classic layouts: 1 section for everything; 2 sections for >= 0 and < 0; 3 or 4
        # for > 0, < 0 and = 0. The negative section renders the magnitude without a sign.
        if n == 1 or (n == 2 and x >= 0) or (n >= 3 and x > 0):
            return s0, True
        if x < 0:
            return numeric[1], False
        return numeric[2], True
    if s0.condition is not None:
        if _holds(s0, x):
            return s0, not _implies_negative(s0)
        if n == 1:
            # A lone condition that fails: General, except that a General body shows '#'.
            if s0.kind is SectionKind.GENERAL and s0.has_general:
                return OVERFLOW, True
            return None, s0.condition[1] >= 0  # a negative bound drops the sign (numeric_core)
    elif x > 0:
        # An unconditioned first section before a conditioned second one takes the positives
        # only: 0;[>1]0 shows '#' for 0 and 0;[>1]0;0.0 shows '0.0' (selection_fallback).
        return s0, True
    s1 = numeric[1]
    if conditioned1:
        if _holds(s1, x):
            return s1, not _implies_negative(s1)
        if n == 2:
            # Both sections refused the value: '#' ([<=0]0;[>1]0 with 0.3; 0;[>1]0 with -2).
            return OVERFLOW, True
        return numeric[2], True  # the third section takes the rest with its sign (-0.3 -> -0.3)
    if n == 2:
        # "everything else" after a failed condition keeps the sign, unless the failing range
        # holds only non-positive values ([>0]0;"neg" shows "neg", [>100]0.00;0 shows "-1").
        return s1, not _complement_non_positive(s0)
    if x < 0:
        return s1, False  # with a third section present, the second is the negative one
    return numeric[2], True  # ...and the third takes zero and the positives that failed


def _renders_zero(cell: FormattedCell) -> bool:
    """True when the width-less text shows no nonzero digit (a ``#`` run is not zero)."""
    return not cell.overflow and not any(c in "123456789" for c in cell.full_text)


def resolve_width(
    width: int | None,
    column_width: float | None,
    font: FontSpec | None,
    measure: Measure | None,
    normal_font: FontSpec | None = None,
    platform: Platform = _MAC,
) -> tuple[float | None, Measure, float | None]:
    """Budget, measure and column width in units for each way a caller limits width.

    ARCHITECTURE.md §8 describes the width model.

    The units are ``None`` outside Excel mode, where the budget is the width in the measure's
    own units.
    ``width`` is a count of characters (or the budget in ``measure``'s own units when a measure
    is given); ``column_width`` is Excel's Column Width number. In Excel mode the column comes
    from ``normal_font`` (default: ``font``), the workbook's Normal font, and the text is
    measured in ``font``, the cell's; General counts characters against the budget in the cell
    font's digits (CAPTURING.md section 2 item 29). Passing both widths raises ``ValueError``.
    """
    if width is not None and column_width is not None:
        msg = "pass width (characters) or column_width (Excel units), not both"
        raise ValueError(msg)
    if column_width is not None:
        if measure is not None:
            msg = "a custom measure goes with width, not column_width"
            raise ValueError(msg)
        if column_width <= 0:
            msg = f"column_width must be positive, not {column_width!r}"
            raise ValueError(msg)
        if platform is _MAC:  # the Mac's key leaves the platform out: hashing it costs time
            return _excel_width(column_width, font, normal_font)
        return _excel_width(column_width, font, normal_font, platform)
    if width is not None and (not isinstance(width, int) or isinstance(width, bool) or width < 1):
        msg = f"width must be a positive int or None, not {width!r}"
        raise ValueError(msg)
    budget = None if width is None else float(width)
    return budget, (measure or character_measure), None


@lru_cache(maxsize=4096)
def _excel_width(
    column_width: float,
    font: FontSpec | None,
    normal_font: FontSpec | None,
    platform: Platform = _MAC,
) -> tuple[float, Measure, float]:
    """Excel mode's budget, measure and units: the same for every cell of a column and font.

    The budget and the measure are in the platform's device units (points on the Mac, pixels on
    Windows).
    """
    normal = font if normal_font is None else normal_font
    font = fitted_font(font, platform)
    cell = glyph_measure(font, platform)
    # a digit is at least a unit wide, as a column's is
    normal_digit, digit = (
        max(glyph_measure(f, platform)("0"), 1.0) for f in (fitted_font(normal, platform), font)
    )
    units = column_units(column_width, normal, platform)
    if normal_font is not None:
        units *= normal_digit / digit  # in the cell font's digits
    # an italic face reaches past its advances: its cell holds that much less, General's
    # characters included (1E-04 shows 0 in a Calibri 11 italic cell at width 5); the padding is
    # the cell font's own, so a cell holds less than the Normal font's beside a larger digit
    # (cell_font_large) and more beside a smaller one (CAPTURING.md section 2 item 142)
    lost = font_overhang(font, platform)
    if normal_font is not None:
        lost += column_padding(digit) - column_padding(normal_digit)
    if lost:
        units -= lost / digit
    budget = column_points(column_width, normal, platform) - column_padding(normal_digit) - lost
    if column_width < 1 and normal_font is not None:
        units = min(units, max(budget, 0.0) / digit)  # under one unit the padding is not whole
    return budget, cell, units


def render(
    fmt: NumberFormat,
    value: object,
    *,
    width: int | None = None,
    column_width: float | None = None,
    font: FontSpec | None = None,
    measure: Measure | None = None,
    date1904: bool = False,
    quirks: Quirks | None = None,
    normal_font: FontSpec | None = None,
    show_zeros: bool = True,
    platform: Platform = _MAC,
    shown: Shown | None = None,
) -> FormattedCell:
    """Render ``value`` under ``fmt``, by the viewer's settings ``shown`` (``None``: en-US)."""
    if shown is None:
        shown = EN_US
    budget, measure, units = resolve_width(
        width, column_width, font, measure, normal_font, platform
    )
    # Excel for Windows stops a fill at 255 characters where the Mac shows a '#' run
    cap = platform.long_fill == "cap"
    if isinstance(value, ExcelError):
        return _render_error(value, budget, measure)
    v = normalize(value, date1904=date1904, quirks=quirks)
    if v.kind is Kind.EMPTY:
        return assemble([], None, "left", width=budget, measure=measure)
    if v.kind is not Kind.NUMBER:
        text = v.text or ""
        align: Align = "left" if v.kind is Kind.TEXT else "center"
        section = fmt.text_section
        is_text = v.kind is Kind.TEXT  # booleans overflow like numbers, text never does...
        if section is None:
            # a format of one General section colors text as is ('[Blue]General' shows 'Total'
            # in blue); a numeric section's color, or several sections', leaves it black
            # (rules.layout.tsv, CAPTURING.md section 2 item 60)
            color = fmt.sections[0].color if is_text and fmt.is_general else None
            return assemble(
                [("lit", text)], color, align, width=budget, measure=measure, overflows=not is_text
            )
        pieces = render_text_section(section, text, None)
        # ...except through a section whose '*' fill comes after the text, which shows '#' when
        # the text does not fit ('@*-' with 'Hello World' at width 6 is '#', '*-@' is the text).
        kinds = [k for k, _ in pieces]
        fill_after_text = "fill" in kinds and kinds.index("fill") > kinds.index("lit")
        if fill_after_text and budget is not None:
            # a fill character without a width is no fill (CAPTURING.md section 2 item 142)
            fill_after_text = measure(next(c for k, c in pieces if k == "fill")) > 0
        overflows = not is_text or fill_after_text
        return assemble(
            pieces,
            section.color,
            align,
            width=budget,
            measure=measure,
            overflows=overflows,
            cap_fill=cap,
        )
    assert v.number is not None
    x = v.number
    if not show_zeros and x == 0 and len(fmt.sections) < 3:
        # a sheet that hides zeros shows nothing for an exact zero unless the format has a zero
        # section (CAPTURING.md section 2 item 45)
        return assemble([], None, "right", width=budget, measure=measure)
    chosen, keep_sign = select(fmt, x)
    cell = _render_number(
        fmt, chosen, keep_sign, x, v.raw, date1904, quirks, budget, measure, units, cap,
        shown, platform.name == "mac",
    )  # fmt: skip
    if (
        keep_sign
        and x < 0
        and isinstance(chosen, Section)
        and chosen.kind is SectionKind.NUMBER
        and _renders_zero(cell)
    ):
        # Excel renders a negative as its magnitude plus a minus sign; when the magnitude
        # renders as zero it renders the positive magnitude again, from section selection
        # onward (lone_zero and conditions_rounding suites): [<=0]0 shows 0.001 for -0.001,
        # [<=0.1]0 shows 0.3 for -0.3, [<=0]0;[>1]0 shows a '#' run for -0.3, [<=0.5]0 shows 0.
        # [<0]0 shows 0 because its sign was already dropped, so nothing is re-rendered.
        magnitude = abs(x)
        chosen, keep_sign = select(fmt, magnitude)
        cell = _render_number(
            fmt,
            chosen,
            keep_sign,
            magnitude,
            abs(v.raw),
            date1904,
            quirks,
            budget,
            measure,
            units,
            cap,
            shown,
            platform.name == "mac",
        )
    return cell


def text_function(
    fmt: NumberFormat,
    value: object,
    *,
    date1904: bool = False,
    quirks: Quirks | None = None,
    platform: Platform = _MAC,
    shown: Shown | None = None,
) -> str | ExcelError:
    """What Excel's ``TEXT`` returns for ``value`` under a format it accepts.

    The width-less rendering already drops ``*`` fills and turns ``_x`` into one space; ``TEXT``
    adds that a blank is 0, an error passes through and a ``#`` run is ``#VALUE!``.
    """
    if isinstance(value, ExcelError):
        return value
    cell = render(
        fmt,
        0 if value is None else value,
        date1904=date1904,
        quirks=quirks,
        platform=platform,
        shown=shown,
    )
    return ExcelError.VALUE if cell.overflow else cell.text


_FRACTION_WHOLE_DIGITS = 99_999_999_999_999  # past it the fraction renderer rounds the whole half
# down to 15 digits and still draws a fraction beside it (render_fraction)


def displayed_number(
    fmt: NumberFormat, value: object, *, date1904: bool = False, quirks: Quirks | None = None
) -> float:
    """The number a cell shows for ``value`` under ``fmt``: what Set precision as displayed stores.

    Each kind of section rounds by the step its renderer draws from, so the number returned
    renders as the number shown (``tests/test_displayed_number.py``).
    """
    if isinstance(value, bool) or not isinstance(value, int | float):
        msg = f"displayed_number takes an int or a float, not {type(value).__name__}"
        raise TypeError(msg)
    v = normalize(value, date1904=date1904, quirks=quirks)
    assert v.number is not None
    # a number under a text format keeps its 15 significant digits, as General does
    shown = v.number if fmt.is_text else _shown(fmt, v.number, v.raw, quirks or Quirks.EXCEL)
    result = float(v.number if shown is None else shown)
    # near the largest double the 15-digit decimal rounds past it: the value as given
    return float(value) if math.isinf(result) else result


def _shown(fmt: NumberFormat, x: Decimal, raw: float, quirks: Quirks) -> Decimal | None:
    """The signed number the selected section shows for ``x``; ``None`` where it shows no digits."""
    chosen, keep_sign = select(fmt, x)
    if chosen is None and len(fmt.numeric) == 1 and fmt.numeric[0].condition is not None:
        # a lone condition the value fails draws it as General, but Excel stores the section's
        # rounding: 1/3 under [>100]0.00 shows 0.333333333 and is stored 0.33 (capture precision)
        chosen = fmt.numeric[0]
    # the number keeps its sign, though a negative section may draw none ('0;0') or its own
    negative = x < 0
    magnitude = abs(x)
    if chosen is None:
        return x  # General: 15 significant digits, whatever the column's width
    if isinstance(chosen, Overflow) or chosen.kind in (SectionKind.EMPTY, SectionKind.DATETIME):
        return None
    shown: Decimal
    if chosen.kind is SectionKind.NUMBER:
        assert chosen.number is not None
        spec = chosen.number
        with localcontext() as ctx:
            ctx.prec = 400
            shown = rounded_number(spec, magnitude)
            shown = shown / Decimal(100) ** spec.percent * Decimal(1000) ** spec.scale
        if keep_sign and negative and shown == 0:
            # a negative shown as zero renders the magnitude again, from section selection on
            # (render); its number is what that rendering shows
            again = _shown(fmt, magnitude, abs(raw), quirks)
            return Decimal(0) if again is None else again
    elif chosen.kind is SectionKind.SCIENTIFIC:
        assert chosen.scientific is not None
        coefficient, exponent = scientific_parts(chosen.scientific, magnitude)
        with localcontext() as ctx:
            ctx.prec = 400
            shown = rounded_number(mantissa_spec(chosen.scientific), coefficient).scaleb(exponent)
    elif chosen.kind is SectionKind.FRACTION:
        assert chosen.fraction is not None
        if magnitude > _FRACTION_WHOLE_DIGITS:
            # 15 integer digits leave a double no room for a fraction: the value's 15 digits
            return x
        parts = fraction_parts(chosen.fraction, raw, quirks)
        if parts is None:
            return None  # a numerator past 32 bits shows '#'
        whole, _, numerator, denominator = parts
        with localcontext() as ctx:
            ctx.prec = 400
            shown = (Decimal(whole) + Decimal(numerator) / Decimal(denominator)) / Decimal(
                100
            ) ** chosen.fraction.percent
    elif chosen.has_general:
        shown = magnitude  # General among literals: 15 significant digits
    else:
        return None  # a section of literals only shows no digits
    return -shown if negative else shown


def text_function_empty_format(
    value: object, *, date1904: bool = False, quirks: Quirks | None = None
) -> str | ExcelError:
    """``TEXT`` under the empty format: a number is empty but for its sign, other values stay."""
    if isinstance(value, ExcelError):
        return value
    v = normalize(value, date1904=date1904, quirks=quirks)
    if v.kind is Kind.NUMBER:
        assert v.number is not None
        return "-" if v.number < 0 else ""
    return v.text or ""


def _general_pieces(x: Decimal, keep_sign: bool, plain: bool) -> tuple[Decimal, list[Piece]]:
    """The General value and pieces of a section that is General alone.

    The plain General format converts the signed value: -0.05 at width 3 is "-0"
    (width_general). Any other General (colored, a section among others, a number through a
    text format) renders the magnitude after a sign piece, as among literals: with less than
    one character left for it, -1.5 under [Red]General at width 1 shows "0"
    (general_zero_sign).
    """
    value = x if keep_sign else abs(x)
    if plain or value >= 0:
        return value, [("general", general_text(value))]
    return abs(x), [("sign", "-"), ("general", general_text(abs(x)))]


def _render_error(error: ExcelError, width: float | None, measure: Measure) -> FormattedCell:
    """An error value: its own text under any format, centered, in the font's color.

    At a width it overflows to a '#' run like a number, by glyph width (#DIV/0! shows at width 6
    and is six '#' at 5, none in a Calibri 14 cell at width 1; error_width, alignment.layout).
    """
    cell = assemble([("lit", str(error))], None, "center", width=width, measure=measure)
    return replace(cell, align="center") if cell.overflow else cell


def _render_number(
    fmt: NumberFormat,
    chosen: Section | Overflow | None,
    keep_sign: bool,
    x: Decimal,
    raw: float,
    date1904: bool,
    quirks: Quirks | None,
    width: float | None = None,
    measure: Measure = character_measure,
    units: float | None = None,
    cap_fill: bool = False,
    shown: Shown = EN_US,
    mac: bool = True,
) -> FormattedCell:
    """Render a number under the selected section."""
    # the plain General format, as opposed to a General section (colored, among others) or a
    # number falling through a text format to General: only it keeps '-0' (cell_font_numeric)
    plain = fmt.is_general and fmt.sections[0].color is None
    if isinstance(chosen, Overflow):
        return overflow(None, width, None, measure)
    negative = keep_sign and x < 0
    magnitude = abs(x)
    pieces: list[Piece]
    general_value: Decimal | None = None
    if chosen is None:
        general_value, pieces = _general_pieces(x, keep_sign, plain)
    elif chosen.kind is SectionKind.EMPTY:
        pieces = []
    elif chosen.kind is SectionKind.NUMBER:
        assert chosen.number is not None
        pieces = render_number(chosen.number, magnitude, negative, shown.point, shown.comma)
    elif chosen.kind is SectionKind.SCIENTIFIC:
        assert chosen.scientific is not None
        pieces = render_scientific(chosen.scientific, magnitude, negative, shown.point, shown.comma)
    elif chosen.kind is SectionKind.FRACTION:
        assert chosen.fraction is not None
        rendered = render_fraction(
            chosen.fraction, raw, negative, quirks or Quirks.EXCEL, shown.point, shown.comma
        )
        if rendered is None:
            return overflow(chosen.color, width, None, measure)
        pieces = rendered
    elif chosen.kind in (SectionKind.GENERAL, SectionKind.TEXT):
        pieces = render_text_section(chosen, None, magnitude)
        if len(pieces) == 1 and pieces[0][0] == "general":
            general_value, pieces = _general_pieces(x, keep_sign, plain)
        else:
            if chosen.has_general:
                general_value = magnitude
            if negative and magnitude != 0:
                # Dropped when the General reduces to zero at a width: General"x" shows "0x".
                pieces.insert(0, ("sign", "-"))
    elif chosen.kind is SectionKind.DATETIME:
        dated = render_datetime(
            chosen,
            raw,
            magnitude,
            date1904=date1904,
            quirks=quirks or Quirks.EXCEL,
            shown=shown,
            mac=mac,
            keep_sign=keep_sign,
        )
        if dated is None:
            return overflow(chosen.color, width, None, measure)
        pieces, general_value = dated
    # a number through a format with only a text section shows General, left-aligned like text
    # (12345 under @ or @" units", alignment.layout); otherwise numbers align right
    align: Align = "left" if chosen is None and fmt.is_text else "right"
    return assemble(
        pieces,
        chosen.color if chosen else None,
        align,
        width=width,
        measure=measure,
        general_value=general_value,
        units=units,
        general_format=plain,
        cap_fill=cap_fill,
        point=shown.point,
    )
